<#
.SYNOPSIS
  Extracts line items from the normalised page texts of one bill of lading.

.DESCRIPTION
  Called by the desktop flow (subflow ExtractLines) through "Run PowerShell script".
  Power Automate's "Parse text" action returns whole matches only, so the
  table rows, which need several values per match, are parsed here with .NET
  named groups. The regex engine is the same one Power Automate uses.

  For each line-item pattern of the carrier profile (then GENERIC), in
  priority order:
    1. find SectionStartRegex in each page text;
    2. cut the text up to SectionEndRegex (or the end of the page);
    3. collapse all whitespace to single spaces;
    4. apply RowRegex repeatedly.
  The first pattern that yields at least one row wins.

.OUTPUTS
  Writes OutCsv (raw values; the flow maps codes and validates) and prints
  the winning PatternID to stdout (empty when nothing matched).

.EXAMPLE
  & 'C:\BOL\scripts\ExtractLineItems.ps1' -PatternsCsv 'C:\BOL\Work\R1\line_patterns.csv' `
     -CarrierProfile 'HPFQ' -PagesDir 'C:\BOL\Work\R1\doc_001' -OutCsv 'C:\BOL\Work\R1\doc_001\lines.csv'
#>
param(
    [Parameter(Mandatory)] [string] $PatternsCsv,
    [Parameter(Mandatory)] [string] $CarrierProfile,
    [Parameter(Mandatory)] [string] $PagesDir,     # page_001.txt, page_002.txt ... (normalised text)
    [Parameter(Mandatory)] [string] $OutCsv
)
$ErrorActionPreference = 'Stop'

$all = Import-Csv -LiteralPath $PatternsCsv | Where-Object { $_.Active -eq 'Y' }
$ordered = @($all | Where-Object { $_.CarrierCode -eq $CarrierProfile } | Sort-Object { [int]$_.Priority })
if ($CarrierProfile -ne 'GENERIC') {
    $ordered += @($all | Where-Object { $_.CarrierCode -eq 'GENERIC' } | Sort-Object { [int]$_.Priority })
}

$pages = Get-ChildItem -LiteralPath $PagesDir -Filter 'page_*.txt' | Sort-Object Name |
         ForEach-Object { [IO.File]::ReadAllText($_.FullName) }

$winner = ''
$rows = New-Object System.Collections.Generic.List[object]
foreach ($p in $ordered) {
    $rows.Clear()
    foreach ($text in $pages) {
        $start = [regex]::Match($text, $p.SectionStartRegex)
        if (-not $start.Success) { continue }
        $rest = $text.Substring($start.Index + $start.Length)
        $end = [regex]::Match($rest, $p.SectionEndRegex)
        $section = if ($end.Success) { $rest.Substring(0, $end.Index) } else { $rest }
        $section = ([regex]::Replace($section, '\s+', ' ')).Trim()
        foreach ($m in [regex]::Matches($section, $p.RowRegex)) {
            $rows.Add([pscustomobject]@{
                PatternID   = $p.PatternID
                Pieces      = $m.Groups['pcs'].Value
                TypeRaw     = $m.Groups['type'].Value.ToUpper()
                WeightRaw   = $m.Groups['wt'].Value
                HazmatRaw   = $m.Groups['hm'].Value.ToUpper()
                Description = $m.Groups['desc'].Value.Trim().ToUpper()
                NMFC        = $m.Groups['nmfc'].Value
                FreightClass= $m.Groups['cls'].Value
            })
        }
    }
    if ($rows.Count -gt 0) { $winner = $p.PatternID; break }
}

# Always write the file (header only when empty) so the flow can read it unconditionally.
$header = 'PatternID,Pieces,TypeRaw,WeightRaw,HazmatRaw,Description,NMFC,FreightClass'
if ($rows.Count -gt 0) {
    $rows | Export-Csv -LiteralPath $OutCsv -NoTypeInformation -Encoding UTF8
} else {
    Set-Content -LiteralPath $OutCsv -Value $header -Encoding UTF8
}
Write-Output $winner
