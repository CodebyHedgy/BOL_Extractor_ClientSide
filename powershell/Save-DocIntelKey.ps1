<#
.SYNOPSIS
  Stores the Azure AI Document Intelligence key, encrypted, for the current Windows user.

.DESCRIPTION
  Run once, interactively, as the same Windows user that runs the desktop flow.
  The key is encrypted with Windows DPAPI (Export-Clixml of a SecureString):
  only this user on this PC can decrypt it. Nothing is stored in the flow,
  the pattern workbook or the repository.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File C:\BOL\scripts\Save-DocIntelKey.ps1
#>
param([string] $Path = "$env:LOCALAPPDATA\BOL\docintel.key.xml")

$secure = Read-Host -AsSecureString -Prompt 'Paste the Document Intelligence key (input hidden)'
New-Item -ItemType Directory -Force -Path (Split-Path $Path) | Out-Null
$secure | Export-Clixml -LiteralPath $Path
Write-Host "Saved to $Path (readable only by $env:USERNAME on $env:COMPUTERNAME)."
