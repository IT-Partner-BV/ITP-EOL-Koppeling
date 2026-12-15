# AIM-rapportering (Volvo): saldi per grootboekrekening / kostenplaats / dagboek uit Exact Online naar het AIM-tekstbestand
# dat de oude EOLVolvoTrucks-tool maakte (AIM_<BMCode>_<AIM-periode>.TXT). Wordt ingelezen door eol_koppeling.ps1 (-Aim).
#
# Formaat (zoals de oude tool, ANSI, CRLF):
#   AA<BMCode> <AIM-periode> ,<sleutellengte><munt>            bv. "AAB68430 0326 ,12EUR"
#   <rekening><kostenplaats 3><soort 3><bedrag 22 rechts><teken>  bv. "600001221XXX          2.154.563,39 "
#   XX<BMCode> <AIM-periode>
#   Bedrag: 2 decimalen, "," decimaal, "." duizendtal, zonder minteken (teken apart: "-" of spatie). Debet = positief.
#
# Sleutel per regel (= de oude tool):
#   - beginsaldo van het boekjaar (transactietype 10/328), elke rekening      -> <rekening>XXXXXX
#   - rekening begint met 1-5 (balans)                                         -> <rekening>XXXXXX  (alle kostenplaatsen samen)
#   - rekening begint met 8                                                    -> <rekening><kp of XXX><INI|CLA|CON|G/L> volgens het dagboek
#   - andere rekeningen (6, 7, 9 ...)                                          -> <rekening><kp of XXX>XXX
#   kp = eerste 3 tekens van de kostenplaatscode.

$script:AimBeginTypes = @(10, 328)   # Opening balance, Year start opening balance

function Get-AimKp([string]$kp) { $k = "$kp".Trim(); if ($k) { $k.Substring(0, [Math]::Min(3, $k.Length)) } else { 'XXX' } }
function Get-AimSoort([string]$dagboek, $instel) {
  $d = "$dagboek".Trim()
  if ($d -and $d -eq "$($instel.INI)".Trim()) { return 'INI' }
  if ($d -and $d -eq "$($instel.CLA)".Trim()) { return 'CLA' }
  if ($d -and $d -eq "$($instel.CON)".Trim()) { return 'CON' }
  'G/L'
}

# $Saldi: rijen van financial/ReportingBalance (GLAccountCode, CostCenterCode, ReportingPeriod, Type, Amount)
# $Lijnen8: rijen van bulk/Financial/TransactionLines voor de rekeningen die met 8 beginnen (GLAccountCode, CostCenter,
#           JournalCode, FinancialPeriod, Type, AmountDC), al gefilterd op boekjaar en periodes
# Geeft per sleutel: Rekening, Kp, Soort, Sleutel, Bedrag (decimal), Bron (aantal rijen)
function Get-AimRegels($Saldi, $Lijnen8, $Instel, [int]$Van, [int]$Tot) {
  $som = @{}   # sleutel -> [decimal]
  $add = { param($rek, $kp, $soort, [decimal]$b) $k = "$rek|$kp|$soort"; if ($som.ContainsKey($k)) { $som[$k] += $b } else { $som[$k] = $b } }
  foreach ($s in @($Saldi)) {
    if ($null -eq $s) { continue }
    $rek = "$($s.GLAccountCode)".Trim(); if (-not $rek) { continue }
    $b = [decimal]$s.Amount
    if ([int]$s.Type -in $script:AimBeginTypes) { & $add $rek 'XXX' 'XXX' $b; continue }
    $p = [int]$s.ReportingPeriod; if ($p -lt $Van -or $p -gt $Tot) { continue }
    $eerste = $rek.Substring(0, 1)
    if ($eerste -eq '8') { continue }   # komt uit de transactielijnen (dagboek nodig)
    if ($eerste -match '^[1-5]$') { & $add $rek 'XXX' 'XXX' $b }
    else { & $add $rek (Get-AimKp $s.CostCenterCode) 'XXX' $b }
  }
  foreach ($l in @($Lijnen8)) {
    if ($null -eq $l) { continue }
    if ([int]$l.Type -in $script:AimBeginTypes) { continue }   # beginsaldo zit al in de saldi
    $p = [int]$l.FinancialPeriod; if ($p -lt $Van -or $p -gt $Tot) { continue }
    $rek = "$($l.GLAccountCode)".Trim(); if (-not $rek.StartsWith('8')) { continue }
    & $add $rek (Get-AimKp $l.CostCenter) (Get-AimSoort $l.JournalCode $Instel) ([decimal]$l.AmountDC)
  }
  # volgorde zoals de oude tool: rekening + kp + soort (OrderBy op tekst = cultuurgevoelig, zoals Sort-Object)
  foreach ($k in @($som.Keys | Sort-Object -CaseSensitive)) {
    $d = $k -split '\|'
    [pscustomobject]@{ Rekening = $d[0]; Kp = $d[1]; Soort = $d[2]; Sleutel = $d[0] + $d[1] + $d[2]; Bedrag = [Math]::Round($som[$k], 2, [MidpointRounding]::AwayFromZero) }
  }
}

$script:AimNfi = New-Object Globalization.NumberFormatInfo
$script:AimNfi.NumberDecimalSeparator = ','; $script:AimNfi.NumberGroupSeparator = '.'; $script:AimNfi.NumberDecimalDigits = 2
function Format-AimBedrag([decimal]$b) {
  $teken = if ($b -lt 0) { '-' } else { ' ' }
  ([Math]::Abs($b)).ToString('N', $script:AimNfi).PadLeft(22) + $teken
}
function Get-AimTekst([string]$BMCode, [string]$Periode, [string]$Sleutel, [string]$Munt, $Regels) {
  $uit = New-Object Collections.Generic.List[string]
  $uit.Add("AA$BMCode $Periode ,$Sleutel$Munt")
  foreach ($r in @($Regels)) { if ($r) { $uit.Add($r.Sleutel + (Format-AimBedrag $r.Bedrag)) } }
  $uit.Add("XX$BMCode $Periode")
  , $uit.ToArray()
}
# Schrijft het AIM-bestand (ANSI 1252 zoals de oude tool) + een CSV om in de Excel te plakken (sleutel;bedrag).
function Write-AimBestand([string]$Map, [string]$BMCode, [string]$Periode, [string]$Sleutel, [string]$Munt, $Regels) {
  if (-not (Test-Path -LiteralPath $Map)) { New-Item -ItemType Directory -Force -Path $Map | Out-Null }
  $txt = Join-Path $Map "AIM_$($BMCode)_$Periode.TXT"
  $regelsTxt = Get-AimTekst $BMCode $Periode $Sleutel $Munt $Regels
  [IO.File]::WriteAllText($txt, (($regelsTxt -join "`r`n") + "`r`n"), [Text.Encoding]::GetEncoding(1252))
  $csv = [IO.Path]::ChangeExtension($txt, '.csv')
  $be = [Globalization.CultureInfo]::GetCultureInfo('nl-BE')
  $c = @('Sleutel;Bedrag') + @(foreach ($r in @($Regels)) { if ($r) { "$($r.Sleutel);$($r.Bedrag.ToString('0.00', $be))" } })
  [IO.File]::WriteAllText($csv, (($c -join "`r`n") + "`r`n"), (New-Object Text.UTF8Encoding $true))
  [pscustomobject]@{ Txt = $txt; Csv = $csv }
}
# Standaard AIM-periode: MMJJ van de einddatum van de laatste periode (bv. 31-03-2026 -> 0326)
function Get-AimPeriodeStandaard([datetime]$eind) { $eind.ToString('MMyy') }
