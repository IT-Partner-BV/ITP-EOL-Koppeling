<#
.SYNOPSIS
  Installeert het programma "Exact Online-koppeling" (eol_gui.ps1): map naar C:\Tools\<pakketnaam> en snelkoppeling op het bureaublad.
.DESCRIPTION
  Starten via Installeer.cmd in de uitgepakte map (dubbelklikken).
  - Kopieert het pakket naar C:\Tools\<naam van de pakketmap> (bv. C:\Tools\KlantEOL).
    Een bestaande klant.psd1 / eol_instellingen.psd1 en de mappen logs, archief en werk blijven onaangeroerd (update = veilig).
  - Snelkoppeling "Exact Online-koppeling" op het bureaublad en in het Startmenu van de huidige Windows-gebruiker.
  - Start het programma.
  Wachtwoorden en de Exact-aanmelding worden per Windows-gebruiker versleuteld bewaard: elke gebruiker die het
  programma gebruikt, stelt die eenmalig in (Instellingen), of gebruik altijd dezelfde Windows-gebruiker.
#>
param([string]$Doel)
$ErrorActionPreference = 'Stop'
$bron = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
# Al geïnstalleerd (snelkoppeling "Exact Online-koppeling*" op het bureaublad of in het Startmenu)? Dan daar bijwerken:
# instellingen, klant.psd1, logs en archief blijven staan. Zo begint enkel een echt nieuwe installatie van nul.
if (-not $Doel) {
  $sh0 = New-Object -ComObject WScript.Shell
  foreach ($m in @([Environment]::GetFolderPath('Desktop'), (Join-Path ([Environment]::GetFolderPath('Programs')) 'IT Partner'))) {
    foreach ($l in @(Get-ChildItem $m -Filter 'Exact Online-koppeling*.lnk' -ErrorAction SilentlyContinue)) {
      if ($sh0.CreateShortcut($l.FullName).Arguments -match '-File "([^"]+\\scripts\\eol_gui\.ps1)"' -and (Test-Path $Matches[1])) {
        $Doel = Split-Path (Split-Path $Matches[1]); Write-Host "  bestaande installatie gevonden: $Doel (wordt bijgewerkt)" -ForegroundColor DarkYellow; break
      }
    }
    if ($Doel) { break }
  }
}
# Pakket van GitHub (ITP-EOL-Koppeling-1.2.3): vaste map zonder versienummer, zodat een latere installatie dezelfde map gebruikt
if (-not $Doel) { $Doel = Join-Path 'C:\Tools' ((Split-Path $bron -Leaf) -replace '-\d+\.\d+\.\d+$', '') }
Write-Host "Exact Online-koppeling installeren" -ForegroundColor Cyan
Write-Host "  van  $bron"
Write-Host "  naar $Doel"

if ($bron.TrimEnd('\') -ne $Doel.TrimEnd('\')) {
  New-Item -ItemType Directory -Force $Doel | Out-Null
  $xf = @(); foreach ($f in 'klant.psd1', 'eol_instellingen.psd1') { if (Test-Path (Join-Path $Doel $f)) { $xf += $f; Write-Host "  $f bestaat al: behouden" -ForegroundColor DarkYellow } }
  $arg = @($bron, $Doel, '/E', '/NJH', '/NJS', '/NP', '/NFL', '/NDL', '/XD', (Join-Path $bron 'logs'), (Join-Path $bron 'archief'), (Join-Path $bron 'werk'))
  if ($xf) { $arg += '/XF'; $arg += $xf }
  & robocopy @arg | Out-Null
  if ($LASTEXITCODE -ge 8) { throw "Kopiëren mislukt (robocopy $LASTEXITCODE)" }
}
Get-ChildItem $Doel -Recurse -File | Unblock-File

$kp = Join-Path $Doel 'klant.psd1'   # optioneel: zonder klant.psd1 stelt de klant alles in via het programma (Instellingen)
$cfg = if (Test-Path $kp) { Import-PowerShellDataFile $kp } else { @{} }
$naam = 'Exact Online-koppeling' + $(if ($cfg.Klant) { " $($cfg.Klant)" })
$gui = Join-Path $Doel 'scripts\eol_gui.ps1'
$sh = New-Object -ComObject WScript.Shell
foreach ($map in @([Environment]::GetFolderPath('Desktop'), (Join-Path ([Environment]::GetFolderPath('Programs')) 'IT Partner'))) {
  New-Item -ItemType Directory -Force $map | Out-Null
  $lnk = $sh.CreateShortcut((Join-Path $map "$naam.lnk"))
  $lnk.TargetPath = Join-Path $PSHOME 'powershell.exe'
  $lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$gui`""
  $lnk.WorkingDirectory = Join-Path $Doel 'scripts'
  $lnk.IconLocation = (Join-Path $Doel 'scripts\eol.ico') + ',0'
  $lnk.Description = 'GDS-bestanden (Volvo) naar Exact Online sturen'
  $lnk.WindowStyle = 7
  $lnk.Save()
  Write-Host "  snelkoppeling: $(Join-Path $map "$naam.lnk")" -ForegroundColor Green
}
Write-Host "`nKlaar. Het programma start nu; later via de snelkoppeling '$naam' op het bureaublad." -ForegroundColor Green
Start-Process (Join-Path $PSHOME 'powershell.exe') -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$gui`"" -WorkingDirectory (Join-Path $Doel 'scripts')
