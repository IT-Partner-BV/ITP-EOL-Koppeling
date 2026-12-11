<#
.SYNOPSIS
  Bewaart het wachtwoord van de share-gebruiker (klant.psd1: PbidatGebruiker)
  DPAPI-versleuteld in %APPDATA%\DmsAgent\<Prefix>-share.xml, en test meteen: opkuisen, verbinden, PBIDAT010 lezen, sluiten.
  Uitvoeren als de Windows-gebruiker van de geplande taak (Administrator), op de server.
#>
$ErrorActionPreference = 'Stop'
$cfg = Import-PowerShellDataFile (Join-Path $PSScriptRoot '..\klant.psd1')
. (Join-Path $PSScriptRoot 'DmsAuth.ps1')
if (-not $cfg.PbidatGebruiker) { throw 'PbidatGebruiker ontbreekt in klant.psd1' }
Set-DmsShareWachtwoord
$f = Connect-DmsShare
if ($f) { Write-Host "TEST MISLUKT: $f" -ForegroundColor Red; exit 1 }
if ($cfg.ContainsKey('ShareControle')) { Get-ChildItem -LiteralPath (Join-Path $cfg.PbidatMap $cfg.ShareControle) | Select-Object -First 20 | Format-Table Name, Length, LastWriteTime -AutoSize }
else { Get-ChildItem -LiteralPath $cfg.PbidatMap -Filter 'PBIDAT*.XLS' | Format-Table Name, Length, LastWriteTime -AutoSize }
Disconnect-DmsShare
Write-Host 'TEST OK' -ForegroundColor Green
