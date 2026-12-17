<#
.SYNOPSIS
  Optional paid-AI fallback: sends one bill of lading that failed validation to an
  Azure AI Document Intelligence custom extraction model.

.DESCRIPTION
  Called by the desktop flow (subflow AIFallback) only when AIFallbackEnabled = TRUE
  and the document failed validation. Enforces a monthly page cap so the free
  F0 tier (500 pages/month at the time of writing) is never exceeded.

  Output (stdout): one JSON object
    { "status": "OK" | "SKIPPED" | "ERROR", "reason": "...", "pagesUsedThisMonth": n,
      "fields": { "BOLNumber": {"value": "...", "confidence": 0.97}, ... },
      "lines":  [ { "Pieces": "...", "PackageType": "...", ... } ] }

  The flow maps these values over the regex results (only where the regex
  value is empty or failed a rule, and only when confidence >= MinConfidence),
  then re-runs validation. A document still failing goes to review as usual.

  Field names in the custom model MUST match the names below (label them this way
  in Document Intelligence Studio): BOLNumber, PRONumber, ShipDate, ShipperName,
  ShipperAddress, ShipperCityStateZip, ConsigneeName, ConsigneeAddress,
  ConsigneeCityStateZip, CarrierName, SCAC, FreightTerms, PONumbers, RefNumbers,
  TotalPieces, TotalWeight, and a table field LineItems with columns
  Pieces, PackageType, Description, Weight, FreightClass, NMFC, Hazmat.

.EXAMPLE
  & 'C:\BOL\scripts\Invoke-DocIntelFallback.ps1' -File 'C:\BOL\Work\R1\doc_001\source.pdf' `
     -Endpoint 'https://myres.cognitiveservices.azure.com' -ModelId 'bol-extractor-v1' `
     -ApiVersion '2024-11-30' -MonthlyPageCap 450 -MaxPages 2 -UsageDir 'C:\BOL\Logs'
#>
param(
    [Parameter(Mandatory)] [string] $File,
    [Parameter(Mandatory)] [string] $Endpoint,
    [Parameter(Mandatory)] [string] $ModelId,
    [string] $ApiVersion = '2024-11-30',
    [int]    $MonthlyPageCap = 450,
    [int]    $MaxPages = 2,
    [Parameter(Mandatory)] [string] $UsageDir,
    [string] $KeyPath = "$env:LOCALAPPDATA\BOL\docintel.key.xml",
    [int]    $TimeoutSeconds = 90
)
$ErrorActionPreference = 'Stop'

function Out-Result($status, $reason, $used, $fields = @{}, $lines = @()) {
    [pscustomobject]@{ status = $status; reason = $reason; pagesUsedThisMonth = $used;
                       fields = $fields; lines = $lines } | ConvertTo-Json -Depth 8 -Compress
}

# ---- monthly page cap -------------------------------------------------------
$usageFile = Join-Path $UsageDir ("ai_usage_{0:yyyyMM}.txt" -f (Get-Date))
$used = if (Test-Path $usageFile) { [int](Get-Content $usageFile -Raw) } else { 0 }
if ($used + $MaxPages -gt $MonthlyPageCap) {
    Out-Result 'SKIPPED' "Monthly page cap $MonthlyPageCap reached ($used used)" $used; return
}

try {
    $key = [Runtime.InteropServices.Marshal]::PtrToStringAuto(
        [Runtime.InteropServices.Marshal]::SecureStringToBSTR((Import-Clixml -LiteralPath $KeyPath)))
    $body = @{ base64Source = [Convert]::ToBase64String([IO.File]::ReadAllBytes($File)) } | ConvertTo-Json
    $uri = "$($Endpoint.TrimEnd('/'))/documentintelligence/documentModels/$($ModelId):analyze" +
           "?api-version=$ApiVersion&pages=1-$MaxPages"
    $headers = @{ 'Ocp-Apim-Subscription-Key' = $key }

    $resp = Invoke-WebRequest -Method Post -Uri $uri -Headers $headers -Body $body `
                              -ContentType 'application/json' -UseBasicParsing
    $opUrl = [string]($resp.Headers['Operation-Location'])

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    do {
        Start-Sleep -Seconds 2
        $r = Invoke-RestMethod -Method Get -Uri $opUrl -Headers $headers
    } while ($r.status -in @('notStarted', 'running') -and (Get-Date) -lt $deadline)

    $pages = [Math]::Max(1, @($r.analyzeResult.pages).Count)
    Set-Content -LiteralPath $usageFile -Value ($used + $pages)

    if ($r.status -ne 'succeeded') { Out-Result 'ERROR' "Analyze status: $($r.status)" ($used + $pages); return }

    $doc = $r.analyzeResult.documents | Select-Object -First 1
    $fields = @{}
    foreach ($prop in $doc.fields.PSObject.Properties) {
        if ($prop.Name -eq 'LineItems') { continue }
        $f = $prop.Value
        $val = if ($f.valueString) { $f.valueString } elseif ($f.valueDate) { $f.valueDate }
               elseif ($null -ne $f.valueNumber) { [string]$f.valueNumber } else { $f.content }
        $fields[$prop.Name] = @{ value = [string]$val; confidence = $f.confidence }
    }
    $lines = @()
    foreach ($row in @($doc.fields.LineItems.valueArray)) {
        $o = [ordered]@{}
        foreach ($c in $row.valueObject.PSObject.Properties) {
            $o[$c.Name] = [string]$(if ($c.Value.valueString) { $c.Value.valueString } else { $c.Value.content })
            $o["$($c.Name)Confidence"] = $c.Value.confidence
        }
        $lines += [pscustomobject]$o
    }
    Out-Result 'OK' '' ($used + $pages) $fields $lines
}
catch {
    Out-Result 'ERROR' $_.Exception.Message $used
}
