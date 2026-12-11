<#
.SYNOPSIS
  Bewaart het wachtwoord van de share-gebruiker (klant.psd1: PbidatGebruiker)
  DPAPI-versleuteld in %APPDATA%\DmsAgent\<Prefix>-share.xml, en test meteen: opkuisen, verbinden, PBIDAT010 lezen, sluiten.
  Uitvoeren als de Windows-gebruiker van de geplande taak (Administrator), op de server.
#>
$ErrorActionPreference = 'Stop'
$kp = Join-Path $PSScriptRoot '..\klant.psd1'   # optioneel; instellingen uit het programma (eol_instellingen.psd1) gaan voor
$cfg = if (Test-Path $kp) { Import-PowerShellDataFile $kp } else { @{ Prefix = 'eol' } }
$ip = Join-Path $PSScriptRoot '..\eol_instellingen.psd1'; if (Test-Path $ip) { $o = Import-PowerShellDataFile $ip; foreach ($s in @($o.Keys)) { $cfg[$s] = $o[$s] } }
. (Join-Path $PSScriptRoot 'DmsAuth.ps1')
if (-not $cfg.PbidatGebruiker) { throw 'Geen share-gebruiker ingesteld (programma > Instellingen > 1. GDS-share, of PbidatGebruiker in klant.psd1)' }
Set-DmsShareWachtwoord
$f = Connect-DmsShare
if ($f) { Write-Host "TEST MISLUKT: $f" -ForegroundColor Red; exit 1 }
if ($cfg.ContainsKey('ShareControle')) { Get-ChildItem -LiteralPath (Join-Path $cfg.PbidatMap $cfg.ShareControle) | Select-Object -First 20 | Format-Table Name, Length, LastWriteTime -AutoSize }
else { Get-ChildItem -LiteralPath $cfg.PbidatMap -Filter 'PBIDAT*.XLS' | Format-Table Name, Length, LastWriteTime -AutoSize }
Disconnect-DmsShare
Write-Host 'TEST OK' -ForegroundColor Green
