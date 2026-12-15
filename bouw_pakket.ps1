<#
.SYNOPSIS
  Maakt het EERSTE installatiepakket voor één klant: dist\<Klant>EOL-<versie>.zip (met zijn klant.psd1).
  Latere versies komen via GitHub (publiceer_release.ps1 + knop/vraag "bijwerken" in het programma).
.DESCRIPTION
  Inhoud: <Klant>EOL\Installeer.cmd + klant.psd1 (uit klanten\<map>) + scripts\.
  Op de server: zip uitpakken, Installeer.cmd dubbelklikken -> C:\Tools\<Klant>EOL + snelkoppeling.
  Een bestaande klant.psd1 op de server blijft behouden (de installer kopieert hem niet over).
.EXAMPLE
  .\bouw_pakket.ps1 -Klant klantnaam -Config <pad naar klant.psd1>
#>
param([Parameter(Mandatory)][string]$Klant, [string]$Config)
$ErrorActionPreference = 'Stop'
# klant.psd1 staat NIET in git (de repo is openbaar): lokaal in klanten\<klant>\ of via -Config <pad>
$cfgPad = if ($Config) { $Config } else { Join-Path $PSScriptRoot "klanten\$Klant\klant.psd1" }
if (-not (Test-Path $cfgPad)) { throw "Geen klant.psd1 gevonden ($cfgPad). Geef het pad met -Config." }
$cfg = Import-PowerShellDataFile $cfgPad
$naam = "$($cfg.Klant -replace '\W', '')EOL"
$tmp = Join-Path ([IO.Path]::GetTempPath()) "eolpakket-$PID"; Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
$map = Join-Path $tmp $naam
New-Item -ItemType Directory -Force "$map\scripts" | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'scripts\*') "$map\scripts\" -Recurse
Copy-Item $cfgPad, (Join-Path $PSScriptRoot 'Installeer.cmd') $map
$dist = Join-Path $PSScriptRoot 'dist'; New-Item -ItemType Directory -Force $dist | Out-Null
$versie = (Get-Content (Join-Path $PSScriptRoot 'scripts\versie.txt') -TotalCount 1).Trim()
$zip = Join-Path $dist "$naam-$versie.zip"
Compress-Archive -Path $map -DestinationPath $zip -Force
Remove-Item -Recurse -Force $tmp
Write-Host "Pakket: $zip" -ForegroundColor Green
