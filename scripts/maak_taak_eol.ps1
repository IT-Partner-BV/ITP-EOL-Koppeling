<#
.SYNOPSIS
  Maakt (of werkt bij) de geplande taak "<Klant> AI - Exact Online": eol_koppeling.ps1 -Taak elk uur, dag en nacht.
  Uitvoeren op de server als de Windows-gebruiker van de taak (Administrator), in de map scripts.

.DESCRIPTION
  Eerst gecontroleerd (de taak wordt niet aangemaakt als iets faalt):
    - EolClientId en EolDivisie ingevuld in klant.psd1
    - Exact-aanmelding van DEZE Windows-gebruiker (eol_koppeling.ps1 -Setup) werkt en de administratie bestaat
    - de GDS-share is bereikbaar als PbidatGebruiker (zet_sharewachtwoord.ps1) en de map EOL bestaat
  De taak draait onder deze gebruiker (wachtwoord gevraagd), omdat het Exact-token en het share-wachtwoord
  DPAPI-versleuteld zijn voor deze gebruiker. Een run zonder bestanden duurt enkele seconden en doet geen Exact-aanroepen.
  Na het aanmaken wordt de taak één keer gestart en het resultaat getoond.

.EXAMPLE
  .\maak_taak_eol.ps1
  .\maak_taak_eol.ps1 -IntervalMinuten 30
#>
param(
  [ValidateRange(15, 720)] [int]$IntervalMinuten = 60,
  [string]$TakenMap = '\IT Partner\'
)
$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$kp = Join-Path $root 'klant.psd1'   # optioneel; instellingen uit het programma (eol_instellingen.psd1) gaan voor
$cfg = if (Test-Path $kp) { Import-PowerShellDataFile $kp } else { @{ Prefix = 'eol' } }
$ip = Join-Path $root 'eol_instellingen.psd1'; if (Test-Path $ip) { $o = Import-PowerShellDataFile $ip; foreach ($s in @($o.Keys)) { $cfg[$s] = $o[$s] } }
. (Join-Path $PSScriptRoot 'DmsAuth.ps1')
$naam = "$($cfg.Klant) AI - Exact Online"
$fouten = 0
$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $admin) { throw 'Als Administrator uitvoeren (ISE: rechtsklik > Als administrator uitvoeren).' }

Write-Host '== Exact Online' -ForegroundColor Cyan
$admins = if ($cfg.EolDealers -is [hashtable] -and $cfg.EolDealers.Count) { ($cfg.EolDealers.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ', ' } else { "$($cfg.EolDivisie)" }
if (-not $cfg.EolClientId -or -not ($cfg.EolDivisie -or ($cfg.EolDealers -is [hashtable] -and $cfg.EolDealers.Count))) { Write-Host 'EolClientId en/of EolDivisie (of EolDealers) ontbreken in klant.psd1' -ForegroundColor Red; $fouten++ }
else {
  $ps = (Get-Process -Id $PID).Path; if ($ps -match 'ise') { $ps = Join-Path $PSHOME 'powershell.exe' }
  $uit = & $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'eol_koppeling.ps1') -Administraties 2>&1 | Out-String
  if ($uit -match 'staat in de lijst' -and $uit -notmatch 'NIET in de lijst|Vul de juiste code') { Write-Host "OK: aanmelding werkt, administratie(s) $admins bereikbaar" -ForegroundColor Green }
  else { Write-Host "Mislukt:`n$uit" -ForegroundColor Red; Write-Host 'Eerst: .\eol_koppeling.ps1 -Setup (als deze gebruiker)' -ForegroundColor Yellow; $fouten++ }
}

Write-Host '== GDS-share' -ForegroundColor Cyan
$bron = if ($cfg.EolMap) { $cfg.EolMap } else { Join-Path $cfg.PbidatMap 'EOL' }
$f = Connect-DmsShare
if ($f) { Write-Host "Mislukt: $f" -ForegroundColor Red; $fouten++ }
else {
  if (Test-Path -LiteralPath $bron) {
    $n = @(Get-ChildItem -LiteralPath $bron -File -Filter '*.XML').Count
    Write-Host "OK: $bron bereikbaar, $n XML-bestanden, Proceeded $(if (Test-Path -LiteralPath (Join-Path $bron 'Proceeded')) { 'bestaat' } else { 'ONTBREEKT (wordt aangemaakt)' })" -ForegroundColor Green
  } else { Write-Host "Niet bereikbaar: $bron" -ForegroundColor Red; $fouten++ }
  Disconnect-DmsShare
}

if (-not ($cfg.MailVan -and $cfg.MailNaar)) { Write-Host 'Let op: MailVan/MailNaar niet ingevuld in klant.psd1, fouten komen enkel in de logs.' -ForegroundColor Yellow }
if ($fouten) { Write-Host "`n$fouten probleem/problemen: taak NIET aangemaakt." -ForegroundColor Red; return }

Write-Host '== Geplande taak' -ForegroundColor Cyan
$gebruiker = "$env:USERDOMAIN\$env:USERNAME"
$cred = Get-Credential -UserName $gebruiker -Message "Windows-wachtwoord van $gebruiker (de taak draait onder dit account, ook als niemand aangemeld is)"
if (-not $cred) { throw 'Geannuleerd' }
$psexe = Join-Path $env:windir 'System32\WindowsPowerShell\v1.0\powershell.exe'
$actie = New-ScheduledTaskAction -Execute $psexe -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot 'eol_koppeling.ps1')`" -Taak" -WorkingDirectory $PSScriptRoot
# dagelijks om 00:15, herhaald elke X minuten gedurende de hele dag (werkt op Server 2016)
$trigger = New-ScheduledTaskTrigger -Daily -At '00:15'
$trigger.Repetition = (New-ScheduledTaskTrigger -Once -At '00:15' -RepetitionInterval (New-TimeSpan -Minutes $IntervalMinuten) -RepetitionDuration (New-TimeSpan -Hours 23 -Minutes 55)).Repetition
$inst = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $naam -TaskPath $TakenMap -Action $actie -Trigger $trigger -Settings $inst `
  -User $cred.UserName -Password $cred.GetNetworkCredential().Password -RunLevel Highest -Force `
  -Description "GDS ACC/MUT-bestanden ($bron) boeken in Exact Online (administratie $admins) en naar Proceeded verplaatsen, elke $IntervalMinuten min. Log: $root\logs\eol-*.log" | Out-Null
Write-Host "OK: $TakenMap$naam, elke $IntervalMinuten min, als $gebruiker" -ForegroundColor Green

Write-Host '== Eerste run (test)' -ForegroundColor Cyan
$voor = Get-Date
Start-ScheduledTask -TaskPath $TakenMap -TaskName $naam
do { Start-Sleep 5; $info = Get-ScheduledTaskInfo -TaskPath $TakenMap -TaskName $naam; $taak = Get-ScheduledTask -TaskPath $TakenMap -TaskName $naam }
while ($taak.State -eq 'Running' -and (Get-Date) -lt $voor.AddMinutes(15))
$logf = Get-ChildItem (Join-Path $root 'logs') -Filter 'eol-*.log' | Where-Object { $_.LastWriteTime -ge $voor.AddSeconds(-5) } | Sort-Object LastWriteTime | Select-Object -Last 1
if ($logf) { Get-Content $logf.FullName -Tail 12 | Where-Object { $_ -and $_ -notmatch '^\*+$' } | ForEach-Object { "  $_" } }
if ($taak.State -eq 'Running') { Write-Host 'De test loopt na 15 min nog; kijk later in de log.' -ForegroundColor Yellow }
elseif ($info.LastTaskResult -eq 0) { Write-Host "Klaar: de taak werkt (resultaat 0). Volgende run: $($info.NextRunTime)" -ForegroundColor Green }
else { Write-Host "De testrun gaf resultaat $($info.LastTaskResult) (0 = OK, 1 = fouten bij boekingen, 2 = gestopt). Bekijk de log hierboven." -ForegroundColor Red }
