# Registratie van een installatie voor de huidige Windows-gebruiker (HKCU: geen admin nodig).
# - HKCU\Software\IT Partner\Exact Online-koppeling\InstallPad: Installeer.cmd vindt de installatie terug (bijwerken i.p.v. opnieuw).
# - HKCU\...\Uninstall\ITP-EOL-Koppeling: vermelding in Windows (Instellingen > Apps) met versie en knop Verwijderen.
# Gebruikt door installeer_eol.ps1 (installeren/verwijderen) en eol_gui.ps1 (bij elke start: pad en versie bijwerken).

$script:EolRegPad = 'HKCU:\Software\IT Partner\Exact Online-koppeling'
$script:EolUninstallPad = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\ITP-EOL-Koppeling'

function Register-EolInstallatie([string]$Doel, [string]$Naam) {
  foreach ($k in $script:EolRegPad, $script:EolUninstallPad) { if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null } }
  Set-ItemProperty $script:EolRegPad -Name InstallPad -Value $Doel
  $versie = ''; try { $versie = "$(Get-Content (Join-Path $Doel 'scripts\versie.txt') -TotalCount 1)".Trim() } catch {}
  $kb = 0; try { $kb = [int](((Get-ChildItem (Join-Path $Doel 'scripts') -Recurse -File -ErrorAction Stop | Measure-Object Length -Sum).Sum) / 1KB) } catch {}
  $ps = Join-Path $PSHOME 'powershell.exe'
  $tekst = @{
    DisplayName     = $Naam
    DisplayVersion  = $versie
    Publisher       = 'IT Partner'
    InstallLocation = $Doel
    DisplayIcon     = Join-Path $Doel 'scripts\eol.ico'
    UninstallString = "`"$ps`" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$(Join-Path $Doel 'scripts\installeer_eol.ps1')`" -Verwijderen -Doel `"$Doel`""
  }
  foreach ($k in $tekst.Keys) { Set-ItemProperty $script:EolUninstallPad -Name $k -Value $tekst[$k] }
  foreach ($k in 'NoModify', 'NoRepair') { New-ItemProperty $script:EolUninstallPad -Name $k -Value 1 -PropertyType DWord -Force | Out-Null }
  New-ItemProperty $script:EolUninstallPad -Name EstimatedSize -Value $kb -PropertyType DWord -Force | Out-Null
  if (-not (Get-ItemProperty $script:EolUninstallPad -Name InstallDate -ErrorAction SilentlyContinue)) {
    Set-ItemProperty $script:EolUninstallPad -Name InstallDate -Value (Get-Date -Format 'yyyyMMdd')
  }
}

function Unregister-EolInstallatie([string]$Doel) {
  # enkel weghalen als het over deze installatie gaat
  $gelijk = { param($a) "$a".TrimEnd('\') -eq "$Doel".TrimEnd('\') }
  if ((Test-Path $script:EolUninstallPad) -and (& $gelijk (Get-ItemProperty $script:EolUninstallPad).InstallLocation)) { Remove-Item $script:EolUninstallPad -Recurse -Force }
  if ((Test-Path $script:EolRegPad) -and (& $gelijk (Get-ItemProperty $script:EolRegPad).InstallPad)) {
    Remove-ItemProperty $script:EolRegPad -Name InstallPad
    if (-not @((Get-Item $script:EolRegPad).Property).Count) { Remove-Item $script:EolRegPad -Force }
  }
}
