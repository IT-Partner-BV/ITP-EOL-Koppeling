<#
.SYNOPSIS
  Werkt het programma "Exact Online-koppeling" bij naar een nieuwe versie. Wordt gestart door eol_gui.ps1 (knop
  "Nu bijwerken") vanuit een tijdelijke map, nooit rechtstreeks.
.DESCRIPTION
  1. Wacht tot het programma (WachtOp = proces-id) gesloten is en tot er geen eol_koppeling.ps1 meer loopt
     (bv. de geplande taak), max. 10 minuten.
  2. Bewaart de huidige scripts in <Doel>\backup\scripts-<vorige versie> (de laatste 3 backups blijven).
  3. Kopieert de nieuwe scripts naar <Doel>\scripts (en Installeer.cmd, als die in de download zit).
     klant.psd1, eol_instellingen.psd1, logs, archief en werk worden nooit aangeraakt.
  4. Lukt het kopiëren niet: de backup wordt teruggezet.
  5. Start het programma opnieuw. Verloop in <Doel>\logs\update-<datum>.log.
#>
param(
  [Parameter(Mandatory)][string]$Bron,
  [Parameter(Mandatory)][string]$Doel,
  [int]$WachtOp,
  [string]$Versie,
  [string]$Vorige,
  [switch]$NietStarten   # enkel voor testen
)
$ErrorActionPreference = 'Stop'
$logMap = Join-Path $Doel 'logs'; New-Item -ItemType Directory -Force $logMap | Out-Null
$log = Join-Path $logMap "update-$(Get-Date -Format 'yyyyMMdd-HHmmss').log"
function Write-Log([string]$t) { Add-Content -Path $log -Value "$(Get-Date -Format 'HH:mm:ss')  $t" -Encoding UTF8 }
$scripts = Join-Path $Doel 'scripts'
$gui = Join-Path $scripts 'eol_gui.ps1'
# Map recursief kopieren zonder robocopy (geeft op RDS/UNC soms enkel code 16 zonder uitleg); per bestand 3 pogingen
function Copy-Map([string]$Van, [string]$Naar) {
  $van = (Get-Item -LiteralPath $Van).FullName.TrimEnd('\')
  New-Item -ItemType Directory -Force -Path $Naar | Out-Null
  foreach ($f in @(Get-ChildItem -LiteralPath $van -Recurse -File -Force)) {
    $d = Join-Path $Naar $f.FullName.Substring($van.Length + 1)
    $m = Split-Path $d; if (-not (Test-Path -LiteralPath $m)) { New-Item -ItemType Directory -Force -Path $m | Out-Null }
    for ($i = 1; ; $i++) {
      try { Copy-Item -LiteralPath $f.FullName -Destination $d -Force -ErrorAction Stop; break }
      catch { if ($i -ge 3) { throw "kopiëren van $($f.Name) mislukt: $($_.Exception.Message)" }; Start-Sleep -Milliseconds 700 }
    }
  }
}
function Start-Programma { Start-Process (Join-Path $PSHOME 'powershell.exe') -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$gui`"" -WorkingDirectory $scripts }

Write-Log "Bijwerken van versie $Vorige naar $Versie"
Write-Log "  bron: $Bron"
Write-Log "  doel: $Doel"
try {
  # 1. wachten
  if ($WachtOp) { try { Wait-Process -Id $WachtOp -Timeout 60 -ErrorAction Stop } catch { Write-Log "  (programma ${WachtOp}: $($_.Exception.Message))" } }
  $tot = (Get-Date).AddMinutes(10)
  while ($true) {
    $bezig = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='pwsh.exe'" -ErrorAction SilentlyContinue |
      Where-Object { $_.CommandLine -match 'eol_koppeling\.ps1' -and $_.CommandLine -match [regex]::Escape($scripts) })
    if (-not $bezig.Count) { break }
    if ((Get-Date) -gt $tot) { throw 'Er loopt al meer dan 10 minuten een verwerking (geplande taak?). Niets gewijzigd; probeer later opnieuw.' }
    Write-Log "  wachten: er loopt nog een verwerking (proces $($bezig[0].ProcessId))"
    Start-Sleep -Seconds 10
  }
  if (-not (Test-Path (Join-Path $Bron 'eol_koppeling.ps1'))) { throw "Geen eol_koppeling.ps1 in $Bron" }

  # 2. backup
  $bkMap = Join-Path $Doel 'backup'; New-Item -ItemType Directory -Force $bkMap | Out-Null
  $bk = Join-Path $bkMap ("scripts-$(if ($Vorige) { $Vorige } else { 'onbekend' })-$(Get-Date -Format 'yyyyMMdd-HHmmss')")
  Copy-Item -Recurse -Force $scripts $bk
  Write-Log "  backup: $bk"
  Get-ChildItem $bkMap -Directory -Filter 'scripts-*' | Sort-Object CreationTime -Descending | Select-Object -Skip 3 | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

  # 3. kopiëren
  try {
    Copy-Map $Bron $scripts
    $inst = Join-Path (Split-Path $Bron -Parent) 'Installeer.cmd'
    if (Test-Path $inst) { Copy-Item $inst (Join-Path $Doel 'Installeer.cmd') -Force }
    Get-ChildItem $scripts -Recurse -File | Unblock-File
  } catch {
    Write-Log "  FOUT: $($_.Exception.Message) - backup terugzetten"
    try { Copy-Map $bk $scripts } catch { Write-Log "  backup terugzetten mislukt: $($_.Exception.Message)" }
    throw
  }
  Write-Log "Klaar: versie $(Get-Content (Join-Path $scripts 'versie.txt') -TotalCount 1 -ErrorAction SilentlyContinue)"
} catch {
  Write-Log "MISLUKT: $($_.Exception.Message)"
  Add-Type -AssemblyName PresentationFramework
  [void][Windows.MessageBox]::Show("Bijwerken naar versie $Versie is niet gelukt:`n`n$($_.Exception.Message)`n`nHet programma start met de vorige versie. Details: $log", 'Exact Online-koppeling', 'OK', 'Warning')
}
if (-not $NietStarten) { Start-Programma }
try { Remove-Item -Recurse -Force (Split-Path $Bron -Parent) -ErrorAction SilentlyContinue } catch {}
