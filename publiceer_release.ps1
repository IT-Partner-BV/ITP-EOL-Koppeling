<#
.SYNOPSIS
  Publiceert een nieuwe versie op GitHub, zodat de programma's bij de klanten ze zelf kunnen binnenhalen.
.DESCRIPTION
  - Versienummer = scripts\versie.txt (eerst verhogen, bv. 1.1.0 -> 1.2.0).
  - Maakt dist\ITP-EOL-Koppeling-<versie>.zip met Installeer.cmd + scripts\ (GEEN klant.psd1: die staat bij de klant).
  - Maakt tag v<versie> en een GitHub-release met die zip; -Notities = de tekst "Wat is er nieuw" die de gebruiker te zien krijgt.
  Vereist: gh (ingelogd met schrijfrechten op de repo), alles gecommit en gepusht.
.EXAMPLE
  .\publiceer_release.ps1 -Notities "- Melding bij verwerken in de stijl van het programma`n- Knop Kopiëren bij het resultaat"
#>
param([Parameter(Mandatory)][string]$Notities, [switch]$Concept)
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
$versie = (Get-Content 'scripts\versie.txt' -TotalCount 1).Trim()
if ($versie -notmatch '^\d+\.\d+\.\d+$') { throw "scripts\versie.txt bevat geen geldig versienummer: '$versie'" }
if (git status --porcelain) { throw 'Er zijn nog niet-gecommitte wijzigingen. Eerst committen en pushen.' }
git fetch -q origin
if ((git rev-parse HEAD) -ne (git rev-parse '@{u}')) { throw 'De branch is niet gelijk met GitHub. Eerst pushen.' }
if (git tag -l "v$versie") { throw "Versie $versie bestaat al. Verhoog scripts\versie.txt." }

$naam = "ITP-EOL-Koppeling-$versie"
$tmp = Join-Path ([IO.Path]::GetTempPath()) "eolrelease-$PID"; Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
$map = Join-Path $tmp $naam
New-Item -ItemType Directory -Force "$map\scripts" | Out-Null
git archive HEAD scripts | tar -x -C $map
Copy-Item 'Installeer.cmd' $map
$dist = Join-Path $PSScriptRoot 'dist'; New-Item -ItemType Directory -Force $dist | Out-Null
$zip = Join-Path $dist "$naam.zip"
Compress-Archive -Path $map -DestinationPath $zip -Force
Remove-Item -Recurse -Force $tmp
Write-Host "Pakket: $zip ($([math]::Round((Get-Item $zip).Length / 1KB)) kB)"

$arg = @('release', 'create', "v$versie", $zip, '--title', "Versie $versie", '--notes', $Notities)
if ($Concept) { $arg += '--draft' }
& gh @arg
if ($LASTEXITCODE) { throw 'gh release create mislukt' }
Write-Host "Gepubliceerd: versie $versie. De programma's bij de klanten vragen bij de volgende start of ze willen bijwerken." -ForegroundColor Green
