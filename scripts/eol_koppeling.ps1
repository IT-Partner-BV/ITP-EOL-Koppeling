<#
.SYNOPSIS
  Koppeling Volvo GDS <-> Exact Online via de REST API (vervangt de EOLVolvoTrucks-tool van Exact, 12-2026).

.DESCRIPTION
  GDS -> Exact (elke run):
    1. Verbindt met de GDS-share als PbidatGebruiker (zelfde mechanisme als dagelijks_delta.ps1).
    2. Eerst ALLE ACC_<dealer>_*.XML (klanten), daarna pas MUT_<dealer>_*.XML (boekingen), op naam = chronologisch.
       - ACC: crm/Accounts aanmaken of bijwerken op code.
       - MUT type 20/21 (verkoopfactuur/-creditnota): salesentry/SalesEntries (dagboek, klant, boekstuknr, regels met btw).
       - MUT type 90 (memoriaal): generaljournalentry/GeneralJournalEntries.
       - Kostendragers (Costunit, per voertuig) die nog niet bestaan, worden aangemaakt met de omschrijving uit het bestand.
    3. Een bestand waarvan ALLES geboekt is (of al in Exact stond) gaat naar <EolMap>\Proceeded.
       Een bestand met fouten blijft staan; de volgende run probeert enkel wat nog niet geboekt is opnieuw.
    Dubbel boeken wordt voorkomen door (a) het register ..\archief\eol_geboekt.csv en (b) vóór elke boeking in Exact
    te kijken of dat dagboek + boekstuknummer (zelfde jaar) al bestaat.

  Exact -> GDS (kredietcontrole, enkel als EolKredietMap ingevuld is, max. 1x per dag vanaf EolKredietUur):
    openstaande posten (read/financial/ReceivablesList) + kredietlimiet per klant -> eExact-XML in EolKredietMap. Daarnaast Creditcheck.txt (formaat van de oude tool, in test).
    LET OP: het formaat is afgeleid uit de oude tool en moet nog bevestigd worden door Volvo.

  Instellingen in ..\klant.psd1 (EolUrl, EolDivisie, EolClientId, EolRedirectUri, EolDealer, EolMap, EolKredietMap, EolKredietUur).
  Client secret + tokens: DPAPI in %APPDATA%\DmsAgent\<Prefix>-eol.xml (enkel leesbaar voor deze Windows-gebruiker
  op deze machine) -> -Setup uitvoeren als de gebruiker van de geplande taak (Administrator).
  Werkt in Windows PowerShell 5.1 en PowerShell 7, zonder modules.

.EXAMPLE
  .\eol_koppeling.ps1 -Setup                 # eenmalig: client secret + aanmelden bij Exact, toont de administraties
  .\eol_koppeling.ps1 -Administraties        # administraties (division) waar de aangemelde gebruiker aan kan
  .\eol_koppeling.ps1 -BtwLijst              # btw-codes per administratie (voor EolGeenBtwCode)
  .\eol_koppeling.ps1 -KlantCode 002689      # alleen lezen: hoe staat deze klant nu in Exact
  .\eol_koppeling.ps1 -Offline -Map C:\test  # enkel bestanden lezen en controleren, geen Exact, niets verplaatst
  .\eol_koppeling.ps1 -Proef                 # opzoekingen in Exact (wat bestaat, wat ontbreekt), NIETS schrijven of verplaatsen
  .\eol_koppeling.ps1                        # echt boeken en verplaatsen
  .\eol_koppeling.ps1 -Taak                  # zoals de geplande taak (foutmail, max. 1 per 4 uur)
  .\eol_koppeling.ps1 -Krediet               # enkel de kredietcontrole-export (ook buiten het uur)
#>
param(
  [switch]$Setup,
  [switch]$Administraties,
  [switch]$BtwLijst,
  [switch]$Offline,
  [switch]$Proef,
  [switch]$Taak,
  [switch]$Krediet,
  [string]$Map,
  [string]$KlantCode,  # enkel opvragen: hoe staat deze klant in Exact (per administratie)
  # ---- voor de GUI (eol_gui.ps1) ----
  [string[]]$Bestanden,  # enkel deze bestandsnamen verwerken (rest blijft staan)
  [switch]$Lijst,        # ACC/MUT-bestanden op de share oplijsten als JSON (leest enkel)
  [string]$SetupCode,    # setup zonder vragen: code uit de redirect; client secret staat al in de kluis (GUI)
  [switch]$Json,         # -Administraties: resultaat als JSON
  [string]$Toon,         # met -Lijst: inhoud van dit ene bestand als JSON (klanten of boekingen)
  [switch]$Bewerk,       # met -Lijst -Toon: de aanpasbare velden (GUI: Bestand bewerken)
  [string]$Wijzigingen,  # met -Lijst -Toon: JSON-bestand met wijzigingen; toepassen en het bestand bewaren
  [switch]$Gui,          # op het einde een JSON-samenvatting (bestanden, fouten met uitleg) voor de GUI
  # ---- AIM-rapportering (Volvo): saldi uit Exact naar AIM_<BMCode>_<periode>.TXT (zie eol_aim.ps1) ----
  [switch]$Aim,          # AIM-bestand maken voor -AimDivisie, boekjaar -AimJaar, periodes -AimVan t/m -AimTot
  [switch]$AimJaren,     # boekjaren en periodes van -AimDivisie (JSON met -Json), voor de keuzelijsten in het programma
  [int]$AimDivisie,
  [int]$AimJaar,
  [int]$AimVan,
  [int]$AimTot,
  [string]$AimPeriode,   # MMJJ in de kop van het bestand (leeg = maand/jaar van het einde van periode -AimTot)
  [string]$AimMap        # waar het bestand komt (leeg = AimMap uit de instellingen, anders <installatie>\AIM)
)
$ErrorActionPreference = 'Stop'
if ([Console]::IsOutputRedirected) { try { [Console]::OutputEncoding = New-Object Text.UTF8Encoding $false } catch {} }
if ($Bestanden) { $Bestanden = @($Bestanden | ForEach-Object { "$_" -split '[;,]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }   # -File geeft "a;b" als één tekst
function Out-GuiJson($o) { [Console]::Out.WriteLine('##JSON##' + ($o | ConvertTo-Json -Depth 8 -Compress)) }
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$kp = Join-Path $root 'klant.psd1'   # optioneel: zonder klant.psd1 komt alles uit eol_instellingen.psd1 (programma)
$cfg = if (Test-Path $kp) { Import-PowerShellDataFile $kp } else { @{ Prefix = 'eol' } }
# Instellingen uit het programma (eol_gui.ps1) gaan in een apart bestand en overschrijven klant.psd1 (klant.psd1 blijft onaangeroerd).
$instPad = Join-Path $root 'eol_instellingen.psd1'   # (niet $gui: botst met de switch -Gui)
if (Test-Path $instPad) { $o = Import-PowerShellDataFile $instPad; foreach ($s in @($o.Keys)) { $cfg[$s] = $o[$s] } }
. (Join-Path $PSScriptRoot 'DmsAuth.ps1')
# Taal: enkel voor de uitleg bij fouten (programma en mail). De log blijft altijd Nederlands.
. (Join-Path $PSScriptRoot 'eol_taal.ps1'); $script:Taal = Get-EolTaal $cfg
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Klant = if ($cfg.Klant) { $cfg.Klant } else { 'DMS' }
$EolUrl = if ($cfg.EolUrl) { "$($cfg.EolUrl)".TrimEnd('/') } else { 'https://start.exactonline.be' }
# Eén dealer (EolDealer + EolDivisie) of meerdere: EolDealers = @{ '000123' = 12345; '000124' = 12346 } (dealer -> division).
# Bij meerdere dealers krijgt elke dealer zijn eigen administratie, opzoektabellen, register-sleutels en kredietbestand.
$Meerdere = $cfg.EolDealers -is [hashtable] -and $cfg.EolDealers.Count -gt 0
$Paren = if ($Meerdere) { @($cfg.EolDealers.GetEnumerator() | Sort-Object Name | ForEach-Object { [pscustomobject]@{ Dealer = "$($_.Name)"; Divisie = [int]$_.Value } }) }
         else { @([pscustomobject]@{ Dealer = $(if ($cfg.EolDealer) { "$($cfg.EolDealer)" } else { '*' }); Divisie = [int]$cfg.EolDivisie }) }
$Dealer = $Paren[0].Dealer
$Divisie = $Paren[0].Divisie
# Dealers die bewust niet naar Exact gaan (programma: '— Niet verwerken —'): niet verwerken en ook niet melden
$Overslaan = @("$($cfg.EolDealersOverslaan)" -split '[;, ]+' | Where-Object { $_ })
$Voor = ''   # voorvoegsel register-sleutel: "<dealer>|" bij meerdere dealers

# Bestandsnaam: <ACC|MUT>_<dealer>_<volgnr>_<datum>_<tijd>.XML. Meestal één volgnr per dealer (_01), maar een dealer
# kan ook meerdere vestigingen/administraties hebben (000092_02, 000092_03 ...). Dealercode van een bestand:
#   1. "<dealer>_<volgnr>" als die zo in de instellingen staat
#   2. "<dealer>_<volgnr>" als het dealernummer meerdere vestigingen heeft (zie hieronder)
#   3. anders "<dealer>" (één vestiging, zoals bij de meeste dealers: _01)
function Get-EolBestanden([string]$Map) {
  $ingesteld = @(@($Paren | ForEach-Object { "$($_.Dealer)" }) + @($Overslaan))   # ook "niet verwerken": een vestiging (000092_02) blijft zo herkend
  $lijst = @(Get-ChildItem -LiteralPath $Map -File | Where-Object { $_.Name -match '^(ACC|MUT)_(\d+)_.*\.xml$' } | ForEach-Object {
    $null = $_.Name -match '^(ACC|MUT)_(\d+)_(?:(\d+)_)?'
    [pscustomobject]@{ Bestand = $_; Soort = $Matches[1].ToUpper(); Nummer = $Matches[2]; Volgnr = "$($Matches[3])" } })
  # Meerdere vestigingen = meerdere volgnummers in de map, of al een "<dealer>_<volgnr>" in de instellingen. Dan is
  # elke vestiging altijd een eigen dealer (ook als enkel "<dealer>" ingesteld staat): zo belandt een vestiging nooit
  # stilletjes in de administratie van een andere. Een vestiging zonder administratie wordt niet verwerkt.
  $meer = @{}; foreach ($g in ($lijst | Group-Object Nummer)) {
    $meer[$g.Name] = (@($g.Group | ForEach-Object Volgnr | Where-Object { $_ } | Sort-Object -Unique).Count -gt 1) -or [bool]@($ingesteld | Where-Object { $_ -like "$($g.Name)_*" }).Count }
  foreach ($b in $lijst) {
    $lang = if ($b.Volgnr) { "$($b.Nummer)_$($b.Volgnr)" } else { $b.Nummer }
    $code = if ($ingesteld -contains $lang) { $lang } elseif ($meer[$b.Nummer]) { $lang } else { $b.Nummer }
    $b | Add-Member -NotePropertyName Dealer -NotePropertyValue $code -PassThru
  }
}
foreach ($m in 'logs','archief','werk') { New-Item -ItemType Directory -Force (Join-Path $root $m) | Out-Null }
$stempel = Get-Date -Format 'yyyyMMdd-HHmm'
$log = Join-Path $root "logs\eol-$stempel$(if ($Proef -or $Offline) { '-proef' }).log"
$Register = Join-Path $root 'archief\eol_geboekt.csv'
$KdCache = Join-Path $root 'archief\eol_kostendragers.txt'
$Kluis = Join-Path $env:APPDATA "DmsAgent\$($cfg.Prefix)-eol.xml"
$script:Stap = 'Start'; $script:Begin = Get-Date
$script:Fouten = New-Object Collections.Generic.List[string]
$script:FoutObj = New-Object Collections.Generic.List[object]   # zelfde fouten, gestructureerd (GUI / mail)

# Exact-foutmeldingen vertalen naar wat een boekhouder moet doen. Eerste treffer per regel; meerdere regels mogelijk.
function Get-FoutUitleg([string]$m) {
  $r = @(
    @('Ongeldige referentie: Betalingsvoorwaarde|betalingsvoorwaarde .* bestaat niet|betalingsconditie .* bestaat niet', 'De betalingsvoorwaarde uit het DMS bestaat niet in Exact. Maak ze aan in Exact (Stamgegevens > Betalingsvoorwaarden) of corrigeer de klant in het DMS.'),
    @('controlecijfer btw|btw-/ondernemingsnummer', 'Het btw-nummer van de klant klopt niet (controlecijfer). Corrigeer het btw-nummer in het DMS; daarna wordt het bestand opnieuw verwerkt.'),
    @('klant .* bestaat niet in Exact', 'De klant van deze boeking bestaat (nog) niet in Exact. Meestal komt hij mee in een ACC-bestand: verwerk eerst de ACC-bestanden, of maak de klant manueel aan.'),
    @('grootboekrekening .* bestaat niet', 'De grootboekrekening uit het DMS bestaat niet in deze Exact-administratie. Maak ze aan in Exact of laat de koppeling in het DMS aanpassen.'),
    @('btw-code .* bestaat niet|geen btw-code zonder btw', 'De btw-code uit het DMS bestaat niet (of is geblokkeerd) in Exact. Kijk de btw-codes na in Exact of stel de code voor regels zonder btw in (Instellingen).'),
    @('kostenplaats .* bestaat niet', 'De kostenplaats uit het DMS bestaat niet in Exact. Maak ze aan in Exact (Stamgegevens > Kostenplaatsen).'),
    @('Kostendrager', 'Probleem met de kostendrager (bv. verplicht of onbekend). Kijk de kostendragers na in Exact.'),
    @('geen boekperiode', 'Er is geen boekperiode in Exact voor de datum van deze boeking. Maak het boekjaar/de periode aan in Exact.'),
    @('[Pp]eriode .* (afgesloten|geblokkeerd)|afgesloten periode', 'De boekperiode is afgesloten in Exact. Heropen de periode of boek in een open periode.'),
    @('niet in evenwicht|klantregel .* <> som', 'De boeking uit het DMS is niet in evenwicht (debet <> credit). Dit moet in het DMS/GDS-bestand rechtgezet worden (contact Volvo).'),
    @('Kon het bestand niet lezen', 'Het bestand van GDS is beschadigd of onvolledig. Laat het opnieuw aanmaken in GDS (of vraag het na bij Volvo) en verwerk het dan opnieuw.'),
    @('Ongeldige referentie: (Land|Provincie)', 'Exact kent het land (of de provincie) van de klant niet. Kijk de landcode van de klant na in het DMS (2 letters, bv. BE of FR) en verwerk het bestand opnieuw.'),
    @('Postcode|postcode','De postcode van de klant wordt geweigerd door Exact. Corrigeer de postcode in het DMS.'),
    @('Daglimiet', 'Exact laat maar een beperkt aantal aanroepen per dag toe. De rest wordt automatisch morgen verwerkt.'),
    @('^(?![\s\S]*niet meer geldig)[\s\S]*(token|aanmelding|invalid_grant|HTTP 401)', 'De koppeling met Exact is verlopen of ingetrokken. Open het programma > Instellingen > 3. Aanmelden bij Exact en meld opnieuw aan.'),
    @('AIM is nog niet ingesteld|BM-code ontbreekt', 'Vul op het tabblad AIM-rapport de BM-code en de dagboeken (INI, CLA, CON) in en klik op ''AIM-instellingen opslaan''.'),
    @('Boekjaar \d+ bestaat niet|Periode \d+ bestaat niet|ligt na periode tot', 'Kies een boekjaar en periodes die in Exact bestaan (vernieuwknop naast de administratie op het tabblad AIM-rapport).'),
    @('^(?![\s\S]*AIM)[\s\S]*nog niet ingesteld', 'Vul de ontbrekende gegevens in via het tabblad Instellingen; die gegevens krijg je van IT Partner.'),
    @('^(?![\s\S]*nog niet ingesteld)[\s\S]*(share|GDS-map niet bereikbaar|1326|1219|netwerk)','De GDS-share is niet bereikbaar of het wachtwoord klopt niet meer. Kijk de share-instellingen na.'),
    @('HTTP 403', 'De Exact-gebruiker heeft geen rechten op deze administratie. Kijk de rechten in Exact na.'),
    @('HTTP 5\d\d', 'Exact gaf een fout terug. Lees de melding van Exact; is ze onduidelijk, probeer later opnieuw.')
  )
  $uit = @(); foreach ($p in $r) { if ($m -match $p[0]) { $uit += T $p[1] } }
  if (-not $uit) { $uit = @(T 'Onbekende fout: stuur deze melding door naar IT Partner.') }
  ($uit | Select-Object -Unique -First 3) -join ' '
}
function Add-Fout([string]$Bestand, [string]$Soort, [string]$Wat, [string]$Melding) {
  $kort = ($Melding -replace '^HTTP \d+ bij \S+ \S+: ', '').Trim()
  $script:Fouten.Add("$(if ($Bestand) { "${Bestand}: " })$Soort $Wat`: $Melding")
  $script:FoutObj.Add([pscustomobject]@{ Bestand = $Bestand; Dealer = $Dealer; Administratie = $Divisie; Soort = $Soort; Wat = $Wat; Melding = $kort; Uitleg = (Get-FoutUitleg $Melding) })
}

# ============================================================== OAuth (Exact Online)
# Access token = 10 min; refresh token = 30 dagen en wordt bij ELKE vernieuwing vervangen -> meteen bewaren.
# Exact weigert een nieuw token zolang het vorige nog geldig is: daarom het access token zelf bijhouden.
function Read-EolKluis {
  if (-not (Test-Path $Kluis)) { throw "Geen Exact-aanmelding voor Windows-gebruiker $env:USERNAME ($Kluis). Eenmalig: .\eol_koppeling.ps1 -Setup (als de gebruiker van de geplande taak)." }
  Import-Clixml $Kluis
}
function Save-EolKluis($k) {
  New-Item -ItemType Directory -Force (Split-Path $Kluis) | Out-Null
  $tmp = "$Kluis.tmp"; $k | Export-Clixml $tmp; Move-Item $tmp $Kluis -Force
}
function Get-Plat([Security.SecureString]$s) { if ($s) { (New-Object Net.NetworkCredential('', $s)).Password } else { '' } }
function Get-Veilig([string]$s) { if ($s) { ConvertTo-SecureString $s -AsPlainText -Force } else { $null } }
function Nu { [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() }

function Invoke-EolToken([hashtable]$Body) {
  try { Invoke-RestMethod -Method Post -Uri "$EolUrl/api/oauth2/token" -Body $Body -ContentType 'application/x-www-form-urlencoded' -UseBasicParsing }
  catch {
    $det = "$($_.ErrorDetails.Message)"
    if ($Body.grant_type -eq 'refresh_token' -and $det -match 'invalid_grant') {
      # Exact laat per Exact-gebruiker en app maar één geldige koppeling toe: een nieuwe aanmelding elders trekt deze in
      throw "De koppeling met Exact is niet meer geldig (Exact: $(if ($det -match 'chainId') { 'koppeling ingetrokken' } else { 'aanmelding verlopen of ingetrokken' })). Meestal is met dezelfde Exact-gebruiker ergens anders aangemeld (andere pc of Windows-gebruiker): Exact laat per gebruiker maar één koppeling met deze app toe. Meld opnieuw aan via Instellingen > 3. Aanmelden bij Exact, en gebruik de koppeling daarna enkel op deze plaats."
    }
    if ($det -match 'invalid_client') { throw "Exact weigert de app: client id of client secret klopt niet (Instellingen > 2. Exact Online-app)." }
    throw "Token aanvragen bij Exact mislukt: $($_.Exception.Message) $det"
  }
}
function Save-EolTokens($k, $r) {
  $k.RefreshToken = Get-Veilig $r.refresh_token
  $k.AccessToken = Get-Veilig $r.access_token
  $k.Verloopt = (Nu) + [int]$r.expires_in
  $k.Vernieuwd = (Get-Date).ToString('s')
  Save-EolKluis $k
}
function Get-EolToken([switch]$Vernieuw) {
  if (-not $Vernieuw -and $script:EolAT -and $script:EolATtot -gt (Nu) + 30) { return $script:EolAT }
  $k = Read-EolKluis
  if (-not $Vernieuw -and $k.AccessToken -and $k.Verloopt -gt (Nu) + 30) { $script:EolAT = Get-Plat $k.AccessToken; $script:EolATtot = $k.Verloopt; return $script:EolAT }
  $r = Invoke-EolToken @{ grant_type = 'refresh_token'; refresh_token = (Get-Plat $k.RefreshToken); client_id = $cfg.EolClientId; client_secret = (Get-Plat $k.ClientSecret) }
  Save-EolTokens $k $r
  $script:EolAT = $r.access_token; $script:EolATtot = $k.Verloopt
  return $script:EolAT
}

# ============================================================== REST-aanroepen
# HttpWebRequest: werkt gelijk in 5.1 en 7, geeft de foutboodschap van Exact en de rate-limit-headers.
$script:ApiN = 0; $script:ApiSw = New-Object Diagnostics.Stopwatch
# Voortgang voor de GUI: "##STAP##dealer|bestand|nr|totaal|tekst" (de GUI toont dat en laat het weg uit het verloop).
function Write-Stap([string]$bestand, [int]$nr, [int]$totaal, [string]$tekst) { if ($Gui) { Write-Host "##STAP##$Dealer|$bestand|$nr|$totaal|$tekst" } }
function Format-Duur([double]$s) {   # 42 s / 3 min 12 s / 1 u 05 min
  $t = [TimeSpan]::FromSeconds([math]::Round($s))
  if ($t.TotalHours -ge 1) { '{0} u {1:00} min' -f [int][math]::Floor($t.TotalHours), $t.Minutes } elseif ($t.TotalMinutes -ge 1) { '{0} min {1} s' -f [int][math]::Floor($t.TotalMinutes), $t.Seconds } else { "$($t.Seconds) s" }
}
function Get-Duur([Diagnostics.Stopwatch]$sw, [int]$n0, [double]$t0) {   # "(12 s, 8 oproepen naar Exact: 9 s)"
  "($([int]$sw.Elapsed.TotalSeconds) s, $($script:ApiN - $n0) oproepen naar Exact: $([int]($script:ApiSw.Elapsed.TotalSeconds - $t0)) s)"
}
function Invoke-Eol([string]$Methode, [string]$Pad, $Body) {
  $script:ApiN++; $script:ApiSw.Start()
  try { Invoke-EolKern $Methode $Pad $Body } finally { $script:ApiSw.Stop() }
}
function Invoke-EolKern([string]$Methode, [string]$Pad, $Body) {
  $url = if ($Pad -match '^https?://') { $Pad } else { "$EolUrl/api/v1/$Divisie/$Pad" }
  for ($poging = 1; ; $poging++) {
    $req = [Net.HttpWebRequest]::Create($url)
    $req.Method = $Methode; $req.Accept = 'application/json'; $req.Timeout = 180000
    $req.Headers['Authorization'] = "Bearer $(Get-EolToken)"
    if ($null -ne $Body) {
      $bytes = [Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 10 -Compress))
      $req.ContentType = 'application/json; charset=utf-8'; $req.ContentLength = $bytes.Length
      $s = $req.GetRequestStream(); $s.Write($bytes, 0, $bytes.Length); $s.Close()
    }
    $resp = $null
    try { $resp = $req.GetResponse() }
    catch [Net.WebException] {
      $resp = $_.Exception.Response
      if (-not $resp) { if ($poging -lt 3) { Start-Sleep -Seconds (15 * $poging); continue }; throw "Exact Online onbereikbaar ($url): $($_.Exception.Message)" }
    }
    $code = [int]$resp.StatusCode
    $sr = New-Object IO.StreamReader($resp.GetResponseStream()); $txt = $sr.ReadToEnd(); $sr.Close()
    $minRest = $resp.Headers['X-RateLimit-Minutely-Remaining']; $minReset = $resp.Headers['X-RateLimit-Minutely-Reset']
    $dagRest = $resp.Headers['X-RateLimit-Remaining']; $resp.Close()
    if ($dagRest) { $script:DagRest = [int]$dagRest }
    $wacht = 0
    if ($minReset) { $wacht = [math]::Ceiling(([int64]$minReset - [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()) / 1000) + 1 }
    if ($code -eq 429 -and $poging -le 5) { $w = [math]::Max(5, [math]::Min(65, $wacht)); Write-Host "  (limiet per minuut bereikt, $w s wachten)" -ForegroundColor DarkYellow; Start-Sleep -Seconds $w; continue }
    if ($code -eq 401 -and $poging -eq 1) { $null = Get-EolToken -Vernieuw; continue }
    # 5xx opnieuw proberen, BEHALVE een 500 met een foutboodschap van Exact: dat is een validatiefout
    # (bv. "Ongeldige referentie: Betalingsvoorwaarde"), opnieuw proberen geeft hetzelfde en kost minuten.
    $heeftBoodschap = $false; try { $heeftBoodschap = [bool](($txt | ConvertFrom-Json).error.message.value) } catch {}
    if ($code -ge 500 -and $poging -le 3 -and -not ($code -eq 500 -and $heeftBoodschap)) { Start-Sleep -Seconds (10 * $poging); continue }
    if ($minRest -and [int]$minRest -le 2 -and $wacht -gt 0) { Start-Sleep -Seconds ([math]::Min(65, $wacht)) }
    if ($code -ge 400) {
      $boodschap = $txt
      try { $j = $txt | ConvertFrom-Json; if ($j.error.message.value) { $boodschap = $j.error.message.value } } catch {}
      if ($boodschap.Length -gt 600) { $boodschap = $boodschap.Substring(0, 600) + '...' }
      throw "HTTP $code bij $Methode $($url -replace '^https?://[^/]+', ''): $boodschap"
    }
    if ($txt) { return ($txt | ConvertFrom-Json) } else { return $null }
  }
}
function Get-EolAlles([string]$Pad) {
  $url = $Pad
  do { $r = Invoke-Eol GET $url; foreach ($x in @($r.d.results)) { if ($null -ne $x) { $x } }; $url = $r.d.__next } while ($url)
}
function Get-EolEerste([string]$Pad) { $r = Invoke-Eol GET $Pad; @($r.d.results) | Select-Object -First 1 }
# Waarde voor in een $filter: ' verdubbelen (OData) en URL-coderen, anders breken tekens als + & # / % de query
# (bv. een kostendrager met '+' werd dan niet gevonden en daarna dubbel aangemaakt: "Gegeven bestaat reeds").
function Esc([string]$s) { [Uri]::EscapeDataString($s.Replace("'", "''")) }
function ConvertFrom-EolDatum($d) {   # "/Date(1733702400000)/" -> DateTime (UTC-datum)
  if ($d -is [datetime]) { return $d }
  if ("$d" -match '/Date\((-?\d+)') { return [DateTimeOffset]::FromUnixTimeMilliseconds([int64]$Matches[1]).UtcDateTime }
  if ($d) { return [datetime]::Parse("$d", $Inv) }; $null
}

# ============================================================== Setup / administraties
function Show-Administraties {
  $me = Get-EolEerste "$EolUrl/api/v1/current/Me?`$select=CurrentDivision,FullName,UserName"
  Write-Host "Aangemeld als $($me.FullName) ($($me.UserName)), huidige administratie $($me.CurrentDivision)" -ForegroundColor Green
  $lijst = @(Get-EolAlles "$EolUrl/api/v1/$($me.CurrentDivision)/system/Divisions?`$select=Code,Description")
  if ($Json) { Out-GuiJson ([pscustomobject]@{ Naam = $me.FullName; Gebruiker = $me.UserName; Administraties = @($lijst | Sort-Object Description | ForEach-Object { [pscustomobject]@{ Code = $_.Code; Naam = $_.Description } }) }); return }
  $lijst | Sort-Object Description | Format-Table @{n='Division (EolDivisie)';e={$_.Code}}, Description -AutoSize | Out-Host
  foreach ($p in $Paren) {
    $wie = if ($Meerdere) { "EolDealers $($p.Dealer) -> $($p.Divisie)" } else { "EolDivisie $($p.Divisie)" }
    if (-not $p.Divisie) { Write-Host 'Vul de juiste code in als EolDivisie (of EolDealers) in klant.psd1.' -ForegroundColor Yellow }
    elseif ($lijst.Code -contains $p.Divisie) { Write-Host "$wie staat in de lijst ($(@($lijst | Where-Object { $_.Code -eq $p.Divisie })[0].Description))." -ForegroundColor Green }
    else { Write-Host "$wie staat NIET in de lijst!" -ForegroundColor Red }
  }
}
if ($Setup) {
  if (-not $cfg.EolClientId) { throw 'EolClientId ontbreekt in klant.psd1 (eigen app in het Exact App Center).' }
  $redir = if ($cfg.EolRedirectUri) { $cfg.EolRedirectUri } else { 'http://www.volvocars.com/be' }
  $sec = Read-Host -AsSecureString "Client secret van de Exact-app ($($cfg.EolClientId))"
  $auth = "$EolUrl/api/oauth2/auth?client_id=$([uri]::EscapeDataString($cfg.EolClientId))&redirect_uri=$([uri]::EscapeDataString($redir))&response_type=code&force_login=1"
  Write-Host "`n1. Open deze link (gebeurt automatisch) en meld aan met de Exact-gebruiker van $Klant; sta de app toe:" -ForegroundColor Cyan
  Write-Host "   $auth"
  try { Start-Process $auth } catch {}
  Write-Host "2. De browser gaat daarna naar ${redir}?code=... (gewone Volvo-site; is code= al weg uit de adresbalk door een doorverwijzing, haal de eerste URL uit de geschiedenis, Ctrl+H)." -ForegroundColor Cyan
  $terug = "$(Read-Host '3. Plak hier de VOLLEDIGE adresregel van die pagina (of enkel de code)')".Trim()
  if ($terug -match '(?:^|[?&])code=([^&\s#]+)') { $codeAuth = [uri]::UnescapeDataString($Matches[1]) }
  elseif ($terug -match '^[^\s/?&=]{30,}$') { $codeAuth = [uri]::UnescapeDataString($terug) }   # enkel de code geplakt
  else { throw 'Geen code=... gevonden in de geplakte adresregel (pas plakken als de browser op de Volvo-site staat).' }
  $r = Invoke-EolToken @{ grant_type = 'authorization_code'; code = $codeAuth; redirect_uri = $redir; client_id = $cfg.EolClientId; client_secret = (Get-Plat $sec) }
  $k = [pscustomobject]@{ ClientSecret = $sec; RefreshToken = $null; AccessToken = $null; Verloopt = 0; Vernieuwd = ''; Ingesteld = (Get-Date).ToString('s'); Door = "$env:USERDOMAIN\$env:USERNAME" }
  Save-EolTokens $k $r
  Write-Host "Aanmelding bewaard (DPAPI) in $Kluis" -ForegroundColor Green
  Show-Administraties
  return
}
if ($SetupCode) {   # GUI: secret staat al (DPAPI) in de kluis, hier enkel de code inwisselen
  if (-not $cfg.EolClientId) { throw 'Client ID ontbreekt.' }
  if (-not (Test-Path $Kluis)) { throw 'Geen client secret bewaard (eerst bewaren in de GUI).' }
  $k = Import-Clixml $Kluis
  if (-not $k.ClientSecret) { throw 'Geen client secret bewaard (eerst bewaren in de GUI).' }
  $redir = if ($cfg.EolRedirectUri) { $cfg.EolRedirectUri } else { 'https://www.volvocars.com/be' }
  $terug = $SetupCode.Trim()
  if ($terug -match '(?:^|[?&])code=([^&\s#]+)') { $codeAuth = [uri]::UnescapeDataString($Matches[1]) }
  elseif ($terug -match '^[^\s/?&=]{30,}$') { $codeAuth = [uri]::UnescapeDataString($terug) }
  else { throw 'Geen code=... gevonden in de geplakte adresregel.' }
  $r = Invoke-EolToken @{ grant_type = 'authorization_code'; code = $codeAuth; redirect_uri = $redir; client_id = $cfg.EolClientId; client_secret = (Get-Plat $k.ClientSecret) }
  $k.Ingesteld = (Get-Date).ToString('s'); $k.Door = "$env:USERDOMAIN\$env:USERNAME"
  Save-EolTokens $k $r
  $script:EolAT = $r.access_token; $script:EolATtot = $k.Verloopt
  Write-Host "Aanmelding bewaard (DPAPI) in $Kluis" -ForegroundColor Green
  $Json = $true; Show-Administraties
  return
}
if ($Administraties) {
  if ($Json) { try { Show-Administraties } catch { Out-GuiJson ([pscustomobject]@{ Fout = $_.Exception.Message; Uitleg = (Get-FoutUitleg $_.Exception.Message) }) }; return }
  Show-Administraties; return
}
if ($KlantCode) {   # alleen lezen: de klant zoals hij nu in Exact staat, in elke administratie van EolDealers
  foreach ($p in $Paren) {
    $Divisie = $p.Divisie
    Write-Host "`n#### Dealer $($p.Dealer) -> administratie $Divisie" -ForegroundColor Cyan
    $gevonden = $null
    foreach ($c in @($KlantCode, $KlantCode.TrimStart('0')) | Select-Object -Unique) {
      if (-not $c) { continue }
      $gevonden = Get-EolEerste "crm/Accounts?`$filter=Code eq '$(Esc $c.PadLeft(18))'&`$select=Code,Name,Status,SearchCode,Phone,Fax,Email,VATNumber,Language,PaymentConditionSales,Blocked,IsSales,AddressLine1,AddressLine2,Postcode,City,Country,Created,Modified,ModifierFullName"
      if ($gevonden) { break }
    }
    if (-not $gevonden) { Write-Host "  klant $KlantCode bestaat niet in deze administratie" -ForegroundColor Yellow; continue }
    [pscustomobject]@{
      Code = "$($gevonden.Code)".Trim(); Naam = $gevonden.Name; Status = $gevonden.Status; Zoekcode = $gevonden.SearchCode
      Adres = "[$($gevonden.AddressLine1)] [$($gevonden.AddressLine2)]"; Postcode = $gevonden.Postcode; Gemeente = $gevonden.City; Land = $gevonden.Country
      Telefoon = $gevonden.Phone; Fax = $gevonden.Fax; Email = $gevonden.Email; Btw = $gevonden.VATNumber; Taal = $gevonden.Language
      Betaalconditie = $gevonden.PaymentConditionSales; Geblokkeerd = $gevonden.Blocked; Klant = $gevonden.IsSales
      Aangemaakt = $(if ($gevonden.Created) { (ConvertFrom-EolDatum $gevonden.Created).ToString('dd-MM-yyyy HH:mm') })
      Gewijzigd = $(if ($gevonden.Modified) { (ConvertFrom-EolDatum $gevonden.Modified).ToString('dd-MM-yyyy HH:mm') }); GewijzigdDoor = $gevonden.ModifierFullName
    } | Format-List | Out-Host
  }
  return
}
if ($BtwLijst) {   # btw-codes per administratie, om EolGeenBtwCode te kiezen (code voor regels zonder btw)
  foreach ($p in $Paren) {
    $Divisie = $p.Divisie
    Write-Host "`n#### Dealer $($p.Dealer) -> administratie $Divisie" -ForegroundColor Cyan
    Get-EolAlles 'vat/VATCodes?$select=Code,Description,Type,Percentage,IsBlocked' | Sort-Object Code |
      Format-Table @{n='Code';e={"'$($_.Code)'"}}, Description, @{n='Type';e={$_.Type}}, @{n='%';e={$_.Percentage}}, IsBlocked -AutoSize | Out-Host
  }
  Write-Host "Type: E = exclusief, I = inclusief, N = geen btw. Zet de code (zonder aanhalingstekens, spaties tellen mee) als EolGeenBtwCode in klant.psd1." -ForegroundColor Yellow
  return
}
if ($AimJaren -or $Aim) {   # AIM-rapportering: enkel lezen in Exact, schrijft een tekstbestand (geen boekingen)
  . (Join-Path $PSScriptRoot 'eol_aim.ps1')
  try {
    if (-not $cfg.EolClientId) { throw 'De Exact-app (client id) is nog niet ingesteld: programma > Instellingen > 2. Exact Online-app (of EolClientId in klant.psd1).' }
    if (-not $AimDivisie) { throw 'Kies een Exact-administratie voor het AIM-rapport.' }
    $Divisie = $AimDivisie
    if ($Aim) {   # eerst de instellingen, dan pas Exact
      try { Start-Transcript -Path (Join-Path $root "logs\eol-aim-$stempel.log") | Out-Null } catch {}
      $instel = $null; if ($cfg.AimAdmins -is [hashtable]) { $instel = $cfg.AimAdmins["$Divisie"] }
      if (-not ($instel -is [hashtable])) { throw "AIM is nog niet ingesteld voor administratie $($Divisie): programma > tabblad AIM-rapport (BM-code, dagboeken INI/CLA/CON)." }
      if (-not "$($instel.BMCode)".Trim()) { throw "BM-code ontbreekt voor administratie $Divisie (programma > tabblad AIM-rapport)." }
    }
    $perioden = @(Get-EolAlles 'financial/FinancialPeriods?$select=FinYear,FinPeriod,StartDate,EndDate' | ForEach-Object {
      [pscustomobject]@{ Jaar = [int]$_.FinYear; Periode = [int]$_.FinPeriod; Van = (ConvertFrom-EolDatum $_.StartDate).Date; Tot = (ConvertFrom-EolDatum $_.EndDate).Date } })
    if ($AimJaren) {
      $jaren = foreach ($g in @($perioden | Group-Object Jaar | Sort-Object { [int]$_.Name } -Descending)) {
        $ps = @($g.Group | Sort-Object Periode)
        [pscustomobject]@{ Jaar = [int]$g.Name; Van = $ps[0].Van.ToString('yyyy-MM-dd'); Tot = $ps[-1].Tot.ToString('yyyy-MM-dd')
          Perioden = @($ps | ForEach-Object { [pscustomobject]@{ Periode = $_.Periode; Van = $_.Van.ToString('yyyy-MM-dd'); Tot = $_.Tot.ToString('yyyy-MM-dd') } }) }
      }
      if ($Json) { Out-GuiJson ([pscustomobject]@{ Divisie = $Divisie; Jaren = @($jaren) }) }
      else { $jaren | ForEach-Object { "{0}: {1} - {2} ({3} periodes)" -f $_.Jaar, $_.Van, $_.Tot, @($_.Perioden).Count } | Out-Host }
      return
    }
    $sw = [Diagnostics.Stopwatch]::StartNew(); $script:ApiN = 0
    $jp = @($perioden | Where-Object { $_.Jaar -eq $AimJaar } | Sort-Object Periode)
    if (-not $jp.Count) { throw "Boekjaar $AimJaar bestaat niet in administratie $Divisie." }
    if ($AimVan -lt 1) { $AimVan = 1 }; if ($AimTot -lt 1) { $AimTot = $jp[-1].Periode }
    if ($AimVan -gt $AimTot) { throw "Periode van ($AimVan) ligt na periode tot ($AimTot)." }
    $eind = @($jp | Where-Object { $_.Periode -eq $AimTot })[0]; if (-not $eind) { throw "Periode $AimTot bestaat niet in boekjaar $AimJaar." }
    $start = @($jp | Where-Object { $_.Periode -eq $AimVan })[0]
    if (-not $AimPeriode) { $AimPeriode = Get-AimPeriodeStandaard $eind.Tot }
    if ($AimPeriode -notmatch '^\d{4}$') { throw "AIM-periode '$AimPeriode' moet 4 cijfers zijn (MMJJ, bv. 0326)." }
    $bm = "$($instel.BMCode)".Trim(); $munt = if ("$($instel.Munt)".Trim()) { "$($instel.Munt)".Trim() } else { 'EUR' }
    $sleutel = if ("$($instel.Sleutel)".Trim()) { "$($instel.Sleutel)".Trim() } else { '12' }
    $doelMap = if ($AimMap) { $AimMap } elseif ($cfg.AimMap) { "$($cfg.AimMap)" } else { Join-Path $root 'AIM' }
    Write-Host "AIM-rapport: administratie $Divisie, BM-code $bm, boekjaar $AimJaar periode $AimVan t/m $AimTot ($($start.Van.ToString('dd-MM-yyyy')) - $($eind.Tot.ToString('dd-MM-yyyy'))), AIM-periode $AimPeriode"
    Write-Host "  dagboeken klasse 8: INI='$($instel.INI)' CLA='$($instel.CLA)' CON='$($instel.CON)'"
    Write-Stap 'AIM' 0 3 'Saldi ophalen uit Exact'
    $saldi = @(Get-EolAlles "financial/ReportingBalance?`$filter=ReportingYear eq $AimJaar&`$select=GLAccount,GLAccountCode,CostCenterCode,ReportingPeriod,Type,Amount,AmountDebit,AmountCredit,Status")
    Write-Host "  $($saldi.Count) saldo-rijen (rekening/kostenplaats/periode/type) $(Get-Duur $sw 0 0)"
    # klasse 8: per dagboek nodig -> transactielijnen, enkel voor de 8-rekeningen met bewegingen in de gekozen periodes
    $gl8 = @($saldi | Where-Object { "$($_.GLAccountCode)".Trim().StartsWith('8') -and [int]$_.Type -notin $script:AimBeginTypes -and [int]$_.ReportingPeriod -ge $AimVan -and [int]$_.ReportingPeriod -le $AimTot } |
      ForEach-Object { "$($_.GLAccount)" } | Where-Object { $_ } | Sort-Object -Unique)
    Write-Stap 'AIM' 1 3 "Klasse 8 per dagboek ophalen ($($gl8.Count) rekeningen)"
    $lijnen8 = New-Object Collections.Generic.List[object]
    for ($i = 0; $i -lt $gl8.Count; $i += 10) {
      $deel = $gl8[$i..([Math]::Min($i + 9, $gl8.Count - 1))]
      $of = ($deel | ForEach-Object { "GLAccount eq guid'$_'" }) -join ' or '
      foreach ($x in @(Get-EolAlles "bulk/Financial/TransactionLines?`$filter=FinancialYear eq $AimJaar and FinancialPeriod ge $AimVan and FinancialPeriod le $AimTot and ($of)&`$select=GLAccountCode,CostCenter,JournalCode,FinancialPeriod,Type,AmountDC")) { if ($x) { $lijnen8.Add($x) } }
    }
    Write-Host "  $($lijnen8.Count) transactielijnen klasse 8 $(Get-Duur $sw 0 0)"
    # controle: per 8-rekening moet de som van de lijnen gelijk zijn aan de saldi (anders mist er iets in de transactielijnen)
    $verschil = @()
    foreach ($g in @($saldi | Where-Object { "$($_.GLAccountCode)".Trim().StartsWith('8') -and [int]$_.Type -notin $script:AimBeginTypes -and [int]$_.ReportingPeriod -ge $AimVan -and [int]$_.ReportingPeriod -le $AimTot } | Group-Object { "$($_.GLAccountCode)".Trim() })) {
      $a = [decimal]($g.Group | Measure-Object Amount -Sum).Sum
      $b = [decimal](@($lijnen8 | Where-Object { "$($_.GLAccountCode)".Trim() -eq $g.Name -and [int]$_.Type -notin $script:AimBeginTypes }) | Measure-Object AmountDC -Sum).Sum
      if ([Math]::Abs($a - $b) -gt 0.01) { $verschil += "rekening $($g.Name): saldi $($a.ToString('N2', $Inv)) <> transactielijnen $($b.ToString('N2', $Inv))" }
    }
    foreach ($v in $verschil) { Write-Host "  LET OP $v" -ForegroundColor Yellow }
    Write-Stap 'AIM' 2 3 'AIM-bestand schrijven'
    $regels = @(Get-AimRegels $saldi $lijnen8.ToArray() $instel $AimVan $AimTot)
    $sleutelFout = @($regels | Where-Object { $_.Sleutel.Length -ne [int]$sleutel } | Select-Object -First 5 | ForEach-Object { $_.Sleutel })
    if ($sleutelFout.Count) { Write-Host "  LET OP sleutel niet $sleutel tekens lang: $($sleutelFout -join ', ') (rekeningcode niet 6 tekens?)" -ForegroundColor Yellow }
    $f = Write-AimBestand $doelMap $bm $AimPeriode $sleutel $munt $regels
    $som = [decimal]0; foreach ($r in $regels) { $som += $r.Bedrag }
    Write-Host "  $($regels.Count) regels, som $($som.ToString('N2', $Inv)) -> $($f.Txt)" -ForegroundColor Green
    Write-Host "  voor Excel: $($f.Csv)"
    Write-Host "Duur: $(Format-Duur $sw.Elapsed.TotalSeconds), $($script:ApiN) oproepen naar Exact$(if ($script:DagRest) { ", Exact API nog $($script:DagRest) aanroepen vandaag" })"
    if ($Json -or $Gui) {
      Out-GuiJson ([pscustomobject]@{ Txt = $f.Txt; Csv = $f.Csv; Regels = $regels.Count; Som = $som; Divisie = $Divisie; BMCode = $bm; Periode = $AimPeriode
        Jaar = $AimJaar; Van = $AimVan; Tot = $AimTot; Waarschuwingen = @($verschil + $(if ($sleutelFout.Count) { "sleutel niet $sleutel tekens: $($sleutelFout -join ', ')" })) })
    }
  } catch {
    Write-Host "FOUT: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "  ($($_.InvocationInfo.ScriptName | Split-Path -Leaf):$($_.InvocationInfo.ScriptLineNumber))" -ForegroundColor DarkGray
    if ($Json -or $Gui) { Out-GuiJson ([pscustomobject]@{ Fout = $_.Exception.Message; Uitleg = (Get-FoutUitleg $_.Exception.Message) }) }
    $script:AimFout = $true
  } finally { try { Stop-Transcript | Out-Null } catch {} }
  if ($script:AimFout) { exit 1 }
  return
}

# ============================================================== Bestanden lezen
function Get-Waarde([string]$s) { if ([string]::IsNullOrWhiteSpace($s)) { return [decimal]0 }; [decimal]::Parse($s.Trim(), [Globalization.NumberStyles]::Number, $Inv) }
# GDS schrijft letters met accent als %XX (Windows-1252), bv. Biblioth%E8que, %DCBERHERRN: omzetten naar de echte letter.
# Enkel %80-%FF, zodat een gewoon procentteken (bv. "100%") niet verandert.
$script:Cp1252 = [Text.Encoding]::GetEncoding(1252)
$script:GdsEscape = [regex]::new('%([89A-Fa-f][0-9A-Fa-f])', 'Compiled')
function ConvertFrom-GdsEscape([string]$s) {
  if (-not $s -or $s.IndexOf('%') -lt 0) { return $s }
  $script:GdsEscape.Replace($s, [Text.RegularExpressions.MatchEvaluator] { param($m) $script:Cp1252.GetString([byte[]]@([Convert]::ToByte($m.Groups[1].Value, 16))) })
}
function Get-Tekst($node, [string]$xpath) { $n = $node.SelectSingleNode($xpath); if ($n) { ConvertFrom-GdsEscape "$($n.InnerText)".Trim() } else { '' } }
function Get-Attr($node, [string]$xpath) { $n = $node.SelectSingleNode($xpath); if ($n) { "$($n.Value)".Trim() } else { '' } }
# GDS-bestanden zeggen "encoding=utf-8", maar niet elk bestand is dat ook: een bestand in Windows-1250 (Pools,
# Tsjechisch, ...) of Windows-1252 (Frans) zou dan helemaal geweigerd worden. Daarom: eerst strikt UTF-8; lukt dat niet,
# dan de codepagina die het best past (1250 als er Centraal-Europese letters uitkomen, anders 1252), of vast via
# EolTekenset in klant.psd1 (bv. 'windows-1250'). Wordt gemeld in de log.
$script:PoolsEtc = [regex]'[ąćęłńśźżĄĆĘŁŃŚŹŻőűŐŰřšžťďňŘŠŽŤĎŇěůĚŮ]'
$script:FransEtc = [regex]'[éèêëàâäçôöûùüïîÉÈÊÀÂÇÔÛÙÏÎ]'
function Read-EolTekst([string]$pad) {
  $b = [IO.File]::ReadAllBytes($pad)
  $start = if ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) { 3 } else { 0 }
  try { return (New-Object Text.UTF8Encoding($false, $true)).GetString($b, $start, $b.Length - $start) } catch {}
  $naam = Split-Path $pad -Leaf
  if ($cfg.EolTekenset) { $enc = [Text.Encoding]::GetEncoding("$($cfg.EolTekenset)") }
  else {
    $t1250 = [Text.Encoding]::GetEncoding(1250).GetString($b, $start, $b.Length - $start)
    $t1252 = [Text.Encoding]::GetEncoding(1252).GetString($b, $start, $b.Length - $start)
    $s1250 = $script:PoolsEtc.Matches($t1250).Count + $script:FransEtc.Matches($t1250).Count
    $s1252 = $script:FransEtc.Matches($t1252).Count
    $enc = if ($s1250 -gt $s1252) { [Text.Encoding]::GetEncoding(1250) } else { [Text.Encoding]::GetEncoding(1252) }
  }
  Write-Host "  let op: $naam is geen geldige UTF-8; gelezen als $($enc.WebName)" -ForegroundColor DarkYellow
  $enc.GetString($b, $start, $b.Length - $start)
}
function Read-EolXml([string]$pad) {
  $t = Read-EolTekst $pad
  $t = $t -replace '^\s*<\?xml[^>]*\?>', ''   # de (eventueel verkeerde) encoding-verklaring doet niet meer mee
  # Stuurtekens zijn niet toegelaten in XML. Het DMS zet soms 0x1A (SUB) in de plaats van een letter die het niet kan
  # schrijven (bv. de Roemeense Ş): vervangen door '?' zodat de rest van het bestand gewoon verwerkt wordt.
  $stuur = [regex]::Matches($t, '[\x00-\x08\x0B\x0C\x0E-\x1F]')
  if ($stuur.Count) {
    $voorbeeld = ($t.Substring([math]::Max(0, $stuur[0].Index - 25), [math]::Min(50, $t.Length - [math]::Max(0, $stuur[0].Index - 25))) -replace '[\x00-\x1F]', '?' -replace '\s+', ' ').Trim()
    Write-Host "  let op: $(Split-Path $pad -Leaf) bevat $($stuur.Count) ongeldig(e) teken(s), vervangen door '?' (bv. ""$voorbeeld"")" -ForegroundColor Yellow
    $t = [regex]::Replace($t, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '?')
  }
  $x = New-Object Xml.XmlDocument; $x.PreserveWhitespace = $false
  try { $x.LoadXml($t) } catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; throw "geen geldig XML-bestand ($($e.Message))" }
  $x
}

function Read-AccBestand([string]$pad) {
  $x = Read-EolXml $pad
  foreach ($a in $x.SelectNodes('/eExact/Accounts/Account')) {
    $adr = $a.SelectSingleNode("Address[@type='VIS']"); if (-not $adr) { $adr = $a.SelectSingleNode('Address') }
    $o = [ordered]@{
      Code = Get-Attr $a '@code'; Name = Get-Tekst $a 'Name'; Status = Get-Attr $a '@status'; SearchCode = Get-Attr $a '@searchcode'
      Phone = Get-Tekst $a 'Phone'; Fax = Get-Tekst $a 'Fax'; Language = Get-Attr $a 'Language/@code'
      Blocked = (Get-Tekst $a 'IsBlocked') -eq '1'; IsSales = (Get-Tekst $a 'IsSales') -eq '1'
      IsSupplier = ((Get-Tekst $a 'IsSupplier') -eq '1') -or ((Get-Tekst $a 'IsPurchase') -eq '1')
      VATNumber = Get-Tekst $a 'VATNumber'; PaymentConditionSales = Get-Attr $a 'SalesPaymentCondition/@code' }
    if ($adr) { $o.AddressLine1 = Get-Tekst $adr 'AddressLine1'; $o.AddressLine2 = Get-Tekst $adr 'AddressLine2'; $o.AddressLine3 = Get-Tekst $adr 'AddressLine3'
                $o.Postcode = Get-Tekst $adr 'PostalCode'; $o.City = Get-Tekst $adr 'City'; $o.Country = Get-Attr $adr 'Country/@code' }
    [pscustomobject]$o
  }
}

# GUI "Inhoud bekijken": klanten (ACC) of boekingen met regels en controle (MUT) van één bestand.
function Get-ToonInhoud([string]$pad) {
  if ((Split-Path $pad -Leaf) -match '^ACC_') { return [pscustomobject]@{ Soort = 'ACC'; Klanten = @(Read-AccBestand $pad) } }
  $b = foreach ($t in @(Read-MutBestand $pad)) {
    $kop = @($t.Regels | Where-Object { $_.Klant })[0]
    [pscustomobject]@{ Boekstuk = $t.Boekstuk; Soort = $(if ($t.Soort -in 20, 21) { 'Verkoop' } else { 'Memoriaal' }); Type = $t.Soort; Dagboek = $t.Dagboek; Datum = $t.Datum
      Klant = $(if ($kop) { $kop.Klant } else { '' }); Omschrijving = $(if ($kop) { $kop.Omschrijving } else { @($t.Regels)[0].Omschrijving })
      Bedrag = $(if ($kop) { $kop.Bedrag } else { ($t.Regels | Where-Object { $_.Bedrag -gt 0 } | Measure-Object Bedrag -Sum).Sum })
      Controle = (@(Test-Boeking $t) -join '; '); Regels = @($t.Regels | Select-Object Lijn, GL, Omschrijving, Klant, Kostenplaats, Kostendrager, Btw, Bedrag, BtwBedrag) }
  }
  [pscustomobject]@{ Soort = 'MUT'; Boekingen = @($b) }
}
function Read-MutBestand([string]$pad) {
  $x = Read-EolXml $pad
  foreach ($t in $x.SelectNodes('/eExact/GLTransactions/GLTransaction')) { ConvertFrom-MutNode $t }
}
function ConvertFrom-MutNode($t) {
    $regels = foreach ($l in $t.SelectNodes('GLTransactionLine')) {
      $fa = $l.SelectSingleNode('ForeignAmount')
      [pscustomobject]@{
        Lijn = [int](Get-Attr $l '@line'); Datum = Get-Tekst $l 'Date'; GL = Get-Attr $l 'GLAccount/@code'; Omschrijving = Get-Tekst $l 'Description'
        Vervaldag = Get-Tekst $l 'DueDate'; Klant = Get-Attr $l 'Account/@code'; Order = Get-Tekst $l 'References/Ordernumber'
        Kostenplaats = Get-Attr $l 'Costcenter/@code'; Kostendrager = Get-Attr $l 'Costunit/@code'; KdOmschrijving = Get-Tekst $l 'Costunit/Description'
        Aantal = Get-Tekst $l 'Quantity'; Munt = Get-Attr $fa 'Currency/@code'; Bedrag = Get-Waarde (Get-Tekst $fa 'Value'); Koers = Get-Tekst $fa 'Rate'
        Btw = Get-Attr $fa 'VAT/@code'; BtwBasis = Get-Waarde (Get-Tekst $fa 'VATBaseAmount'); BtwBedrag = Get-Waarde (Get-Tekst $fa 'VATAmount'); HeeftBtw = [bool]$fa.SelectSingleNode('VAT') }
    }
    [pscustomobject]@{
      Boekstuk = [int](Get-Attr $t '@entry'); Soort = [int](Get-Attr $t 'TransactionType/@number'); Dagboek = Get-Attr $t 'Journal/@code'
      Betaalconditie = Get-Attr $t 'PaymentCondition/@code'; Datum = Get-Tekst $t 'Date'; Regels = @($regels | Sort-Object Lijn) }
}

# ============================================================== Bestand bewerken (GUI, enkel als het in de instellingen aanstaat)
# Aanpasbare velden: naam -> XPath t.o.v. het Account (ADR/ = het bezoekadres), de GLTransaction of de GLTransactionLine.
$script:BewerkVelden = @{
  ACC = [ordered]@{ Name = 'Name'; AddressLine1 = 'ADR/AddressLine1'; AddressLine2 = 'ADR/AddressLine2'; AddressLine3 = 'ADR/AddressLine3'
                    Postcode = 'ADR/PostalCode'; City = 'ADR/City'; Country = 'ADR/Country/@code'; VATNumber = 'VATNumber'
                    PaymentConditionSales = 'SalesPaymentCondition/@code'; Language = 'Language/@code'; Phone = 'Phone'; Fax = 'Fax' }
  Kop = [ordered]@{ Datum = 'Date'; Dagboek = 'Journal/@code' }
  Regel = [ordered]@{ GL = 'GLAccount/@code'; Omschrijving = 'Description'; Klant = 'Account/@code'; Kostenplaats = 'Costcenter/@code'
                      Kostendrager = 'Costunit/@code'; KdOmschrijving = 'Costunit/Description'; Btw = 'ForeignAmount/VAT/@code'
                      Bedrag = 'ForeignAmount/Value'; BtwBasis = 'ForeignAmount/VATBaseAmount'; BtwBedrag = 'ForeignAmount/VATAmount'
                      Datum = 'Date'; Vervaldag = 'DueDate' }
}
$script:BewerkBedragen = 'Bedrag', 'BtwBasis', 'BtwBedrag'
function Get-AccAdres($a) { $adr = $a.SelectSingleNode("Address[@type='VIS']"); if (-not $adr) { $adr = $a.SelectSingleNode('Address') }; $adr }
function Get-BewerkWaarde($node, [string]$pad) {
  if ($pad -like 'ADR/*') { $node = Get-AccAdres $node; $pad = $pad.Substring(4); if (-not $node) { return '' } }
  $deel = $pad -split '/@'
  $n = if ($deel[0]) { $node.SelectSingleNode($deel[0]) } else { $node }
  if (-not $n) { return '' }
  if ($deel.Count -gt 1) { "$($n.GetAttribute($deel[1]))" } else { "$($n.InnerText)" }
}
function Set-BewerkWaarde($node, [string]$pad, [string]$waarde) {
  if ($pad -like 'ADR/*') {
    $adr = Get-AccAdres $node
    if (-not $adr) { $adr = $node.OwnerDocument.CreateElement('Address'); $adr.SetAttribute('type', 'VIS'); $adr.SetAttribute('default', '1'); [void]$node.AppendChild($adr) }
    $node = $adr; $pad = $pad.Substring(4)
  }
  $deel = $pad -split '/@'
  $n = $node
  if ($deel[0]) {
    foreach ($naam in $deel[0] -split '/') {
      $kind = $n.SelectSingleNode($naam)
      if (-not $kind) { if ($waarde -eq '') { return }; $kind = $n.OwnerDocument.CreateElement($naam); [void]$n.AppendChild($kind) }
      $n = $kind
    }
  }
  if ($deel.Count -gt 1) { $n.SetAttribute($deel[1], $waarde) } else { $n.InnerText = $waarde }
}
# Bedrag in de stijl van GDS schrijven (000000081.65 / -00000081.65): zelfde lengte als het oude, anders gewoon 81.65
function Format-GdsBedrag([decimal]$b, [string]$oud) {
  $t = [math]::Abs($b).ToString('0.00', $Inv)
  if ($oud -match '^\s*-?0\d') { $t = $t.PadLeft($oud.Trim().Length - [int]($b -lt 0), '0') }
  if ($b -lt 0) { "-$t" } else { $t }
}
function Get-BewerkInhoud([string]$pad) {
  $x = Read-EolXml $pad
  if ((Split-Path $pad -Leaf) -match '^ACC_') {
    $i = 0
    $rec = foreach ($a in $x.SelectNodes('/eExact/Accounts/Account')) {
      $o = [ordered]@{ I = $i; Code = Get-Attr $a '@code' }; $i++
      foreach ($v in $script:BewerkVelden.ACC.GetEnumerator()) { $o[$v.Name] = Get-BewerkWaarde $a $v.Value }
      [pscustomobject]$o
    }
    return [pscustomobject]@{ Soort = 'ACC'; Velden = @($script:BewerkVelden.ACC.Keys); Klanten = @($rec) }
  }
  $i = 0
  $b = foreach ($t in $x.SelectNodes('/eExact/GLTransactions/GLTransaction')) {
    $o = [ordered]@{ I = $i; Boekstuk = Get-Attr $t '@entry'; Type = Get-Attr $t 'TransactionType/@number' }; $i++
    foreach ($v in $script:BewerkVelden.Kop.GetEnumerator()) { $o[$v.Name] = Get-BewerkWaarde $t $v.Value }
    $o.Controle = (@(Test-Boeking (ConvertFrom-MutNode $t)) -join '; ')
    $l = 0
    $o.Regels = @(foreach ($r in $t.SelectNodes('GLTransactionLine')) {
      $ro = [ordered]@{ L = $l; Lijn = Get-Attr $r '@line' }; $l++
      foreach ($v in $script:BewerkVelden.Regel.GetEnumerator()) {
        $w = Get-BewerkWaarde $r $v.Value
        $ro[$v.Name] = if ($script:BewerkBedragen -contains $v.Name -and "$w".Trim()) { (Get-Waarde $w).ToString('0.00', $Inv) } else { $w }
      }
      [pscustomobject]$ro
    })
    [pscustomobject]$o
  }
  [pscustomobject]@{ Soort = 'MUT'; VeldenKop = @($script:BewerkVelden.Kop.Keys); VeldenRegel = @($script:BewerkVelden.Regel.Keys); Boekingen = @($b) }
}
# Wijzigingen = @( @{ T = index boeking/klant; L = index regel (-1 = kop/klant); Veld; Oud; Nieuw } ).
# Oud moet nog kloppen (anders is het bestand intussen veranderd). Boekingen moeten nadien nog kloppen (Test-Boeking).
# Origineel -> archief\bewerkt\, elke wijziging -> logs\bewerkingen.log. Wijzigingsdatum van het bestand blijft dezelfde.
function Save-BewerkWijzigingen([string]$pad, $wijzLijst) {
  $naam = Split-Path $pad -Leaf; $acc = $naam -match '^ACC_'
  $x = Read-EolXml $pad
  $nodes = if ($acc) { @($x.SelectNodes('/eExact/Accounts/Account')) } else { @($x.SelectNodes('/eExact/GLTransactions/GLTransaction')) }
  $log = @(); $geraakt = @{}
  foreach ($w in @($wijzLijst)) {
    $t = [int]$w.T; $l = [int]$w.L; $veld = "$($w.Veld)"
    if ($t -lt 0 -or $t -ge $nodes.Count) { throw "Record $t bestaat niet (meer) in $naam." }
    $node = $nodes[$t]
    if ($acc) { $def = $script:BewerkVelden.ACC; $wie = "klant $(Get-Attr $node '@code')" }
    elseif ($l -lt 0) { $def = $script:BewerkVelden.Kop; $wie = "boekstuk $(Get-Attr $node '@entry')" }
    else {
      $regels = @($node.SelectNodes('GLTransactionLine'))
      if ($l -ge $regels.Count) { throw "Regel $l van boekstuk $(Get-Attr $node '@entry') bestaat niet (meer)." }
      $wie = "boekstuk $(Get-Attr $node '@entry') lijn $(Get-Attr $regels[$l] '@line')"; $node = $regels[$l]; $def = $script:BewerkVelden.Regel
    }
    if (-not $def.Contains($veld)) { throw "Veld '$veld' mag niet aangepast worden." }
    $nu = Get-BewerkWaarde $node $def[$veld]; $nieuw = "$($w.Nieuw)".Trim()
    if ($script:BewerkBedragen -contains $veld) {
      $gelijk = if ("$($w.Oud)".Trim() -or "$nu".Trim()) { (Get-Waarde $nu) -eq (Get-Waarde "$($w.Oud)") } else { $true }
      if ($nieuw) { $d = [decimal]0; if (-not [decimal]::TryParse($nieuw, [Globalization.NumberStyles]::Number, $Inv, [ref]$d)) { throw "$wie, $($veld): '$nieuw' is geen geldig bedrag." }; $nieuw = Format-GdsBedrag $d $nu }
    } else { $gelijk = "$nu".Trim() -eq "$($w.Oud)".Trim() }
    if (-not $gelijk) { throw "$wie, $($veld): het bestand is intussen veranderd (nu '$("$nu".Trim())', verwacht '$("$($w.Oud)".Trim())'). Open het bestand opnieuw." }
    Set-BewerkWaarde $node $def[$veld] $nieuw
    $geraakt[$t] = $true
    $log += "$wie | $($veld): '$("$nu".Trim())' -> '$nieuw'"
  }
  if (-not $acc) {
    $prob = foreach ($t in ($geraakt.Keys | Sort-Object)) { $p = @(Test-Boeking (ConvertFrom-MutNode $nodes[$t])); if ($p.Count) { "boekstuk $(Get-Attr $nodes[$t] '@entry'): $($p -join '; ')" } }
    if ($prob) { return [pscustomobject]@{ Ok = $false; Problemen = @($prob) } }
  }
  # bewaren: origineel naar archief\bewerkt, nieuw bestand via .tmp in dezelfde map
  $bk = Join-Path $root 'archief\bewerkt'; New-Item -ItemType Directory -Force $bk | Out-Null
  $kopie = Join-Path $bk "$([IO.Path]::GetFileNameWithoutExtension($naam))_$(Get-Date -Format 'yyyyMMdd_HHmmss')$([IO.Path]::GetExtension($naam))"
  $info = Get-Item -LiteralPath $pad; $datum = $info.LastWriteTime
  Copy-Item -LiteralPath $pad -Destination $kopie
  $tmp = "$pad.tmp"
  $set = New-Object Xml.XmlWriterSettings; $set.Indent = $true; $set.IndentChars = '    '; $set.Encoding = New-Object Text.UTF8Encoding($false)
  $xw = [Xml.XmlWriter]::Create($tmp, $set); try { $x.Save($xw) } finally { $xw.Close() }
  Move-Item -LiteralPath $tmp -Destination $pad -Force
  (Get-Item -LiteralPath $pad).LastWriteTime = $datum
  $wieDoet = "$env:USERDOMAIN\$env:USERNAME"; $stempel = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
  $regels = foreach ($r in $log) { "$stempel  $wieDoet  $naam  $r" }
  Add-Content -Path (Join-Path $root 'logs\bewerkingen.log') -Value $regels -Encoding UTF8
  foreach ($r in $log) { Write-Host "  aangepast: $r" }
  [pscustomobject]@{ Ok = $true; Aantal = $log.Count; Origineel = $kopie }
}

# Controle van één boeking (zonder Exact). Geeft een lijst met problemen terug (leeg = OK).
function Test-Boeking($t) {
  $p = @()
  if (@(20, 21, 90) -notcontains $t.Soort) { $p += "onbekend transactietype $($t.Soort)" }
  if (-not $t.Dagboek) { $p += 'geen dagboek' }
  if (-not $t.Regels.Count) { $p += 'geen regels' }
  foreach ($r in $t.Regels) { if ($r.Munt -and $r.Munt -ne 'EUR') { $p += "lijn $($r.Lijn): munt $($r.Munt) (enkel EUR voorzien)" } }
  if ($t.Soort -in 20, 21) {
    $kop = @($t.Regels | Where-Object { $_.Klant })
    if ($kop.Count -ne 1) { $p += "verwacht 1 klantregel, gevonden $($kop.Count)" }
    else {
      $rest = @($t.Regels | Where-Object { -not $_.Klant })
      $som = [decimal]0; foreach ($r in $rest) { $som += $r.Bedrag + $r.BtwBedrag }
      if ([math]::Abs($som + $kop[0].Bedrag) -gt 0.01) { $p += "klantregel $($kop[0].Bedrag) <> som omzet+btw $(-$som)" }
    }
  } else {
    $som = [decimal]0; foreach ($r in $t.Regels) { $som += $r.Bedrag + $(if ($r.HeeftBtw) { $r.BtwBedrag } else { 0 }) }
    if ([math]::Abs($som) -gt 0.01) { $p += "boeking niet in evenwicht (saldo $som)" }
  }
  $p
}

# ============================================================== Opzoektabellen in Exact
function Get-Opzoek([switch]$Volledig, [string[]]$Klantcodes = @()) {
  $sw = [Diagnostics.Stopwatch]::StartNew(); $n0 = $script:ApiN; $t0 = $script:ApiSw.Elapsed.TotalSeconds
  # Klanten (ACC) hebben enkel de betalingscondities nodig; grootboek, dagboeken, btw, kostenplaatsen en perioden
  # enkel als er boekingen (MUT) zijn. Scheelt tientallen API-aanroepen per administratie.
  Write-Host 'Opzoektabellen ophalen uit Exact...'
  $script:Betaalcondities = @{}; foreach ($c in Get-EolAlles 'cashflow/PaymentConditions?$select=Code') { $script:Betaalcondities["$($c.Code)".Trim()] = "$($c.Code)" }
  $script:Klanten = @{}
  $script:Kostendragers = New-Object 'Collections.Generic.HashSet[string]'; $script:KdNieuw = New-Object 'Collections.Generic.HashSet[string]'
  if (Test-Path $KdCache) { foreach ($c in Get-Content $KdCache) { if ($c) { [void]$script:Kostendragers.Add($c) } } }
  Initialize-Klanten $Klantcodes
  if (-not $Volledig) { $script:GL = @{}; $script:Dagboeken = @{}; $script:DagboekBtw = @{}; $script:BtwCodes = @{}; $script:Kostenplaatsen = @{}; $script:Perioden = @()
    Write-Host "  $($script:Betaalcondities.Count) betalingscondities$(if ($script:KlantGevraagd.Count) { ", $($script:KlantGevraagd.Count) klanten" }) (enkel klanten: de rest is niet nodig) $(Get-Duur $sw $n0 $t0)"; return }
  $script:GL = @{}; foreach ($g in Get-EolAlles 'financial/GLAccounts?$select=ID,Code') { $script:GL["$($g.Code)".Trim()] = $g.ID }
  $script:Dagboeken = @{}; $script:DagboekBtw = @{}; foreach ($j in Get-EolAlles 'financial/Journals?$select=Code,Type,AllowVAT') { $script:Dagboeken["$($j.Code)".Trim()] = $j.Type; $script:DagboekBtw["$($j.Code)".Trim()] = [bool]$j.AllowVAT }
  # Geblokkeerde btw-codes tellen niet mee (Exact weigert ze toch). EolGeenBtwCode = één code of @{ '<dealer>' = '<code>' }.
  $script:BtwCodes = @{}; $script:GeenBtw = $null; $script:GeenBtwOms = ''; $oms = @{}
  foreach ($v in Get-EolAlles 'vat/VATCodes?$select=Code,Type,Description,IsBlocked') {
    if ($v.IsBlocked -eq $true) { continue }
    $script:BtwCodes["$($v.Code)".Trim()] = "$($v.Code)"; $oms["$($v.Code)".Trim()] = $v.Description
    if (-not $script:GeenBtw -and $v.Type -eq 'N') { $script:GeenBtw = "$($v.Code)"; $script:GeenBtwOms = $v.Description }
  }
  $gb = if ($cfg.EolGeenBtwCode -is [hashtable]) { $cfg.EolGeenBtwCode[$Dealer] } else { $cfg.EolGeenBtwCode }
  if ($gb) {
    $script:GeenBtw = $script:BtwCodes["$gb".Trim()]; $script:GeenBtwOms = $oms["$gb".Trim()]
    if (-not $script:GeenBtw) { Write-Host "  LET OP: EolGeenBtwCode '$gb' bestaat niet of is geblokkeerd in administratie $Divisie -> afrondingen tot 0,03 gaan naar de btw van de grootste regel, andere regels zonder btw geven een fout" -ForegroundColor Yellow }
  }
  Write-Host "  btw-code voor regels zonder btw (bv. afronding 756000): $(if ($script:GeenBtw) { "'$($script:GeenBtw.Trim())' $($script:GeenBtwOms)" } else { 'GEEN (zet EolGeenBtwCode in klant.psd1; zie -BtwLijst)' })"
  $script:Kostenplaatsen = @{}; foreach ($c in Get-EolAlles 'hrm/Costcenters?$select=Code') { $script:Kostenplaatsen["$($c.Code)".Trim()] = "$($c.Code)" }
  $script:Perioden = @(Get-EolAlles 'financial/FinancialPeriods?$select=FinYear,FinPeriod,StartDate,EndDate' | ForEach-Object {
    [pscustomobject]@{ Jaar = $_.FinYear; Periode = $_.FinPeriod; Van = (ConvertFrom-EolDatum $_.StartDate).Date; Tot = (ConvertFrom-EolDatum $_.EndDate).Date } })
  Write-Host "  $($script:GL.Count) grootboekrekeningen, $($script:Dagboeken.Count) dagboeken, $($script:BtwCodes.Count) btw-codes, $($script:Kostenplaatsen.Count) kostenplaatsen, $($script:Betaalcondities.Count) betalingscondities, $($script:Perioden.Count) perioden$(if ($script:KlantGevraagd.Count) { ", $($script:KlantGevraagd.Count) klanten" }) $(Get-Duur $sw $n0 $t0)"
}
# Enkel de klanten die in de bestanden van deze dealer voorkomen, per 15 codes in één oproep (met alle velden, voor de
# vergelijking bij ACC). Vroeger: alle 17.000+ klanten van de administratie via de bulk-API, wat per dealer minuten kostte.
# Niet gevonden bij een gevraagde code = bestaat niet. Lukt een oproep niet, dan zoekt Find-Klant die klanten apart op.
$KlantVelden = 'Name','Phone','Fax','Blocked','IsSales','IsSupplier','VATNumber','AddressLine1','AddressLine2','AddressLine3','Postcode','City','Country','Status','SearchCode','Language','PaymentConditionSales'
function Initialize-Klanten([string[]]$codes) {
  $script:KlantInfo = @{}; $script:KlantGevraagd = New-Object 'Collections.Generic.HashSet[string]'
  $uniek = @($codes | Where-Object { $_ } | ForEach-Object { $_.Trim() } | Sort-Object -Unique)
  for ($i = 0; $i -lt $uniek.Count; $i += 15) {
    $deel = $uniek[$i..([math]::Min($i + 14, $uniek.Count - 1))]
    $voorw = @(foreach ($c in $deel) { @($c, $c.TrimStart('0')) | Where-Object { $_ } | Select-Object -Unique | ForEach-Object { "Code eq '$(Esc $_.PadLeft(18))'" } }) -join ' or '
    try {
      foreach ($a in @(Get-EolAlles "crm/Accounts?`$filter=$voorw&`$select=ID,Code,$($KlantVelden -join ',')")) {
        $c = "$($a.Code)".Trim(); if (-not $c) { continue }
        $script:KlantInfo[$c] = $a; $kort = $c.TrimStart('0'); if ($kort -and -not $script:KlantInfo.ContainsKey($kort)) { $script:KlantInfo[$kort] = $a }
      }
      foreach ($c in $deel) { [void]$script:KlantGevraagd.Add($c) }
    } catch { Write-Host "  (klanten vooraf ophalen lukte niet, ik zoek ze een voor een op: $($_.Exception.Message))" -ForegroundColor DarkYellow; break }
  }
}
# Klantcodes uit de ACC- en MUT-bestanden (onleesbare bestanden overslaan: die geven later hun eigen fout).
function Get-Klantcodes($bestanden) {
  foreach ($f in $bestanden) {
    try { $x = Read-EolXml $f.FullName; foreach ($n in $x.SelectNodes('/eExact/Accounts/Account/@code | //GLTransactionLine/Account/@code')) { $n.Value } } catch {}
  }
}
# Zelfde gegevens als in Exact? Dan hoeft de klant niet opnieuw bijgewerkt te worden.
function Test-KlantGelijk($body, $bestaand) {
  if (-not $bestaand) { return $false }
  foreach ($k in $body.Keys) {
    $n = $body[$k]; $o = $bestaand.$k
    if ($n -is [bool] -or $o -is [bool]) { if ([bool]$n -ne [bool]$o) { return $false }; continue }
    if ("$n".Trim() -cne "$o".Trim()) { return $false }
  }
  $true
}
function Get-Periode([datetime]$d) {
  if ($Offline) { return [pscustomobject]@{ Jaar = $d.Year; Periode = $d.Month } }
  $p = @($script:Perioden | Where-Object { $d.Date -ge $_.Van -and $d.Date -le $_.Tot }) | Select-Object -First 1
  if (-not $p) { throw "geen boekperiode in Exact voor $($d.ToString('dd-MM-yyyy'))" }; $p
}
function Set-OfflineCodes($t) {
  if ($null -eq $script:GL) { $script:GL = @{}; $script:BtwCodes = @{}; $script:Kostenplaatsen = @{}; $script:Betaalcondities = @{}; $script:DagboekBtw = @{}; $script:GeenBtw = '<geen-btw>' }
  if ($t.Betaalconditie) { $script:Betaalcondities[$t.Betaalconditie] = $t.Betaalconditie }
  foreach ($r in $t.Regels) { $script:GL[$r.GL] = "<GL $($r.GL)>"; if ($r.Btw) { $script:BtwCodes[$r.Btw] = $r.Btw }; if ($r.Kostenplaats) { $script:Kostenplaatsen[$r.Kostenplaats] = $r.Kostenplaats } }
}
$script:GL = $null; $script:OfflineJson = New-Object Collections.Generic.List[object]; $script:ProefJson = New-Object Collections.Generic.List[object]
$script:Resultaat = New-Object Collections.Generic.List[object]
$script:KlantLog = New-Object Collections.Generic.List[object]   # klanten uit ACC-bestanden: Nieuw / Bijgewerkt (GUI: lijst nieuwe klanten)
function Add-KlantLog($a, $body, [string]$bestand, [string]$actie) {
  $script:KlantLog.Add([pscustomobject]@{ Actie = $actie; Code = "$($a.Code)".Trim(); Naam = $a.Name; Adres = $a.AddressLine1; Postcode = $a.Postcode; Gemeente = $a.City
    Land = $(if ($body -and $body.Contains('Country')) { $body.Country } else { "$($a.Country)".Trim() }); Btw = $a.VATNumber; Dealer = $Dealer; Administratie = $Divisie; Bestand = $bestand })
}
# Klantcode: Exact bewaart codes rechts uitgelijnd op 18 tekens. Probeer de code zoals ze is en zonder voorloopnullen.
function Find-Klant([string]$code) {
  if ($Offline) { return "<klant $code>" }
  if ($script:Klanten.ContainsKey($code)) { return $script:Klanten[$code] }
  if ($null -ne $script:KlantInfo -and $script:KlantGevraagd.Contains($code.Trim())) {   # vooraf opgevraagd: niet gevonden = bestaat niet
    $a = $script:KlantInfo[$code.Trim()]; if (-not $a -and $code.TrimStart('0')) { $a = $script:KlantInfo[$code.TrimStart('0')] }
    if ($a) { $script:Klanten[$code] = $a.ID; return $a.ID }
    return $null
  }
  $id = $null
  foreach ($c in @($code, $code.TrimStart('0')) | Select-Object -Unique) {
    if (-not $c) { continue }
    $r = Get-EolEerste "crm/Accounts?`$filter=Code eq '$(Esc $c.PadLeft(18))'&`$select=ID,Code"
    if ($r) { $id = $r.ID; break }
  }
  if ($id) { $script:Klanten[$code] = $id }
  return $id
}
function Confirm-Kostendrager([string]$code, [string]$oms) {
  if (-not $code -or $Offline -or $script:Kostendragers.Contains($code)) { return }
  $r = if ($script:KdNieuw.Contains($code)) { $null } else { Get-EolEerste "hrm/Costunits?`$filter=Code eq '$(Esc $code)'&`$select=ID" }
  if (-not $r) {
    if ($Proef) { Write-Host "  (proef) kostendrager $code '$oms' zou aangemaakt worden"; [void]$script:Kostendragers.Add($code); return }
    try {
      $null = Invoke-Eol POST 'hrm/Costunits' @{ Code = $code; Description = $(if ($oms) { $oms } else { $code }) }
      Write-Host "  kostendrager aangemaakt: $code $oms"
    } catch {
      # Exact zegt dat hij al bestaat, maar het opzoeken vond hem niet (andere schrijfwijze, opzoekfout, ...):
      # dan gewoon gebruiken. Klopt de code toch niet, dan weigert Exact de boeking zelf met een duidelijke melding.
      # Exact antwoordt in de taal van de gebruiker: NL "Gegeven bestaat reeds", FR "Données existantes", EN "already exists".
      if ("$($_.Exception.Message)" -match 'bestaat reeds|bestaat al|already exist|existante|existe d[eé]j[aà]|bereits vorhanden') {
        Write-Host "  kostendrager $code bestond al in Exact (niet gevonden bij het opzoeken), wordt gebruikt" -ForegroundColor DarkYellow
      } else { throw "kostendrager '$code' aanmaken lukte niet: $($_.Exception.Message)" }
    }
  }
  [void]$script:Kostendragers.Add($code); Add-Content -Path $KdCache -Value $code -Encoding UTF8
}

# ============================================================== Register (wat is al geboekt)
$script:Geboekt = @{}
if (Test-Path $Register) { foreach ($r in Import-Csv $Register) { $script:Geboekt["$($r.Soort)|$($r.Sleutel)"] = $r } }
function Add-Register([string]$soort, [string]$sleutel, [string]$id, [string]$bestand, [string]$hoe) {
  $r = [pscustomobject]@{ Tijd = (Get-Date).ToString('s'); Soort = $soort; Sleutel = $sleutel; ExactId = $id; Bestand = $bestand; Resultaat = $hoe }
  $r | Export-Csv -Path $Register -Append -NoTypeInformation -Encoding UTF8
  $script:Geboekt["$soort|$sleutel"] = $r
}

# ============================================================== Verwerken
# Landcode zoals Exact ze wil: ISO 3166 met 2 letters (BE, FR, ...). Het DMS geeft soms 3 letters (FRA), een autocode (F, B, D)
# of niets. Leeg of onbekend -> $null: dan wordt het land niet meegestuurd (Exact: "Ongeldige referentie: Land" + "Provincie").
# FX = oude ISO-code "France métropolitaine" (DMS van Franse klanten), FXX idem in 3 letters.
$script:LandIso2 = $null; $script:LandIso3 = $null
$script:LandAuto = @{ A = 'AT'; B = 'BE'; D = 'DE'; E = 'ES'; F = 'FR'; FX = 'FR'; FXX = 'FR'; I = 'IT'; L = 'LU'; P = 'PT'; S = 'SE'; H = 'HU'; N = 'NO'; UK = 'GB'; EL = 'GR'; IRL = 'IE'; FIN = 'FI' }
function Get-EolLand([string]$c) {
  $c = "$c".Trim().ToUpper(); if (-not $c) { return $null }
  if ($script:LandAuto.ContainsKey($c)) { return $script:LandAuto[$c] }
  if ($null -eq $script:LandIso2) {   # eenmalig: alle landen die Windows kent (zonder exceptions: die vervuilen het transcript)
    $script:LandIso2 = @{}; $script:LandIso3 = @{}
    foreach ($cu in [Globalization.CultureInfo]::GetCultures('SpecificCultures')) {
      try { $r = New-Object Globalization.RegionInfo $cu.Name } catch { continue }
      $script:LandIso2[$r.TwoLetterISORegionName.ToUpper()] = $true; $script:LandIso3[$r.ThreeLetterISORegionName.ToUpper()] = $r.TwoLetterISORegionName.ToUpper()
    }
  }
  if ($c.Length -eq 2 -and $script:LandIso2.ContainsKey($c)) { return $c }
  if ($c.Length -eq 3) { return $script:LandIso3[$c] }
  $null
}
# Btw-nummer zoals Exact het wil: landprefix + cijfers, zonder spaties/punten/streepjes. Het DMS geeft vaak 'BE 0123.456.789',
# '0123456789' of het oude Belgische nummer met 9 cijfers. Belgisch = BE + 10 cijfers (eerste 0 of 1) met mod-97-controle,
# anders weigert Exact de klant ("Ongeldig btw-nummer" / "Numéro de TVA invalide"). Ongeldig = niet meesturen.
function Get-EolBtw([string]$btw, [string]$land) {
  $s = ("$btw".ToUpper() -replace '[^A-Z0-9]', '')
  if (-not $s) { return @{ Waarde = ''; Ongeldig = $true } }
  $pre = ''; $rest = $s
  if ($s -match '^([A-Z]{2})(.*)$') { $pre = $Matches[1]; $rest = $Matches[2] }
  elseif ($land) { $pre = $(if ($land -eq 'GR') { 'EL' } else { $land }) }
  if ($rest -notmatch '\d') { return @{ Waarde = $s; Ongeldig = $true } }   # bv. 'NEANT', 'PARTICULIER'
  if ($pre -eq 'BE') {
    if ($rest -match '^\d{9}$') { $rest = "0$rest" }
    $ok = $rest -match '^[01]\d{9}$'
    if ($ok) { $ok = (97 - ([int64]$rest.Substring(0, 8) % 97)) -eq [int]$rest.Substring(8, 2) }
    if (-not $ok) { return @{ Waarde = $s; Ongeldig = $true } }
  }
  @{ Waarde = "$pre$rest"; Ongeldig = $false }
}
function Get-AccountBody($a) {
  $b = [ordered]@{ Name = $a.Name; Phone = $a.Phone; Fax = $a.Fax; Blocked = $a.Blocked; IsSales = $a.IsSales; VATNumber = $a.VATNumber
                   AddressLine1 = $a.AddressLine1; AddressLine2 = $a.AddressLine2; AddressLine3 = $a.AddressLine3; Postcode = $a.Postcode; City = $a.City }
  $land = Get-EolLand $a.Country
  if ($land) { $b.Country = $land }
  if ("$($a.VATNumber)".Trim()) { $v = Get-EolBtw $a.VATNumber $land
    if ($v.Ongeldig) { $b.Remove('VATNumber'); $b['_BtwWeg'] = "$($a.VATNumber)".Trim() } else { $b.VATNumber = $v.Waarde } }
  if ($a.IsSupplier) { $b.IsSupplier = $true }
  if ($a.Status) { $b.Status = $a.Status }
  if ($a.SearchCode) { $b.SearchCode = $a.SearchCode }
  if ($a.Language) { $b.Language = $a.Language }
  if ($a.PaymentConditionSales) { $b.PaymentConditionSales = $a.PaymentConditionSales }
  $b
}
function Invoke-AccBestand($f) {
  $fout = 0; $n = 0; $sw = [Diagnostics.Stopwatch]::StartNew(); $n0 = $script:ApiN; $t0 = $script:ApiSw.Elapsed.TotalSeconds
  $klanten = @(Read-AccBestand $f.FullName); Write-Stap $f.Name 0 $klanten.Count 'klant'
  foreach ($a in $klanten) {
    $n++; if ($n % 5 -eq 0) { Write-Stap $f.Name $n $klanten.Count 'klant' }
    $body = $null
    try {
      if (-not $a.Code -or -not $a.Name) { throw 'code of naam ontbreekt' }
      if ($Offline) { continue }
      $id = Find-Klant $a.Code
      # Betalingsvoorwaarde vooraf nakijken (Exact zegt enkel "Ongeldige referentie"). Bestaat ze niet in deze administratie:
      # nieuwe klant = fout; bestaande klant = bijwerken zonder de betalingsvoorwaarde (die in Exact blijft) + melding.
      $bvWeg = $null
      if ($a.PaymentConditionSales) {
        if ($script:Betaalcondities.ContainsKey("$($a.PaymentConditionSales)".Trim())) { $a.PaymentConditionSales = $script:Betaalcondities["$($a.PaymentConditionSales)".Trim()] }
        elseif (-not $id) { throw "betalingsvoorwaarde '$($a.PaymentConditionSales)' bestaat niet in Exact (administratie $Divisie)" }
        else { $bvWeg = "$($a.PaymentConditionSales)".Trim() }
      }
      $body = Get-AccountBody $a
      if ($body.Contains('_BtwWeg')) { $bw = $body['_BtwWeg']; $body.Remove('_BtwWeg')
        Write-Host "  LET OP klant $($a.Code) $($a.Name): btw-nummer '$bw' uit het DMS is ongeldig; het btw-nummer in Exact blijft ongewijzigd" -ForegroundColor Yellow }
      if ($bvWeg) { $body.Remove('PaymentConditionSales')
        Write-Host "  LET OP klant $($a.Code) $($a.Name): betalingsvoorwaarde '$bvWeg' uit het DMS bestaat niet in administratie $Divisie; de betalingsvoorwaarde in Exact blijft ongewijzigd" -ForegroundColor Yellow }
      if (-not $body.Contains('Country')) {
        $wat = if ("$($a.Country)".Trim()) { "landcode '$("$($a.Country)".Trim())' uit het DMS is onbekend" } else { 'geen land in het bestand' }
        Write-Host "  LET OP klant $($a.Code) $($a.Name): $wat; het land in Exact blijft ongewijzigd" -ForegroundColor Yellow
      }
      $bestaand = $null
      if ($id -and $script:KlantInfo) { $bestaand = $script:KlantInfo[$a.Code.Trim()]; if (-not $bestaand -and $a.Code.TrimStart('0')) { $bestaand = $script:KlantInfo[$a.Code.TrimStart('0')] } }
      # Ander land dan in Exact: de provincie in Exact hoort bij het oude land en wordt dan ongeldig -> leegmaken.
      if ($bestaand -and $body.Contains('Country') -and "$($bestaand.Country)".Trim() -and "$($bestaand.Country)".Trim() -ne $body.Country) { $body.State = $null }
      $gelijk = $id -and (Test-KlantGelijk $body $bestaand)
      if ($Proef) { Write-Host "  (proef) klant $($a.Code) $($a.Name): $(if ($gelijk) { 'ongewijzigd' } elseif ($id) { 'bijwerken' } else { 'NIEUW aanmaken' })"; if (-not $id) { $script:Klanten[$a.Code] = "<nieuw $($a.Code)>"; Add-KlantLog $a $body $f.Name 'Nieuw' } elseif (-not $gelijk) { Add-KlantLog $a $body $f.Name 'Bijgewerkt' }; continue }
      if ($gelijk) { Write-Host "  klant $($a.Code) $($a.Name): ongewijzigd" -ForegroundColor DarkGray; continue }
      # Weigert Exact het btw-nummer toch (formaat van een ander land, ...): opnieuw zonder btw-nummer (dat in Exact blijft).
      # Exact antwoordt in de taal van de gebruiker: NL btw, FR TVA, EN VAT.
      $methode = if ($id) { 'PUT' } else { 'POST' }; $pad = if ($id) { "crm/Accounts(guid'$id')" } else { 'crm/Accounts' }
      if (-not $id) { $body.Code = $a.Code }
      try { $r = Invoke-Eol $methode $pad $body }
      catch {
        if (-not ($body.Contains('VATNumber') -and "$($body.VATNumber)".Trim() -and "$($_.Exception.Message)" -match '(?i)btw|TVA|VAT')) { throw }
        $bw = $body.VATNumber; $body.Remove('VATNumber'); $r = Invoke-Eol $methode $pad $body
        Write-Host "  LET OP klant $($a.Code) $($a.Name): btw-nummer '$bw' geweigerd door Exact; het btw-nummer in Exact blijft ongewijzigd" -ForegroundColor Yellow
      }
      if ($id) { $hoe = 'bijgewerkt'
        if ($bestaand) { foreach ($k in $body.Keys) { try { $bestaand.$k = $body[$k] } catch {} } } }
      else { $id = $r.d.ID; $script:Klanten[$a.Code] = $id; $hoe = 'aangemaakt'
        if ($null -ne $script:KlantInfo) { $nw = [pscustomobject]$body; $nw | Add-Member ID $id -Force; $script:KlantInfo[$a.Code.Trim()] = $nw } }
      Add-Register 'Klant' "$Voor$($a.Code)" $id $f.Name $hoe
      Add-KlantLog $a $body $f.Name $(if ($hoe -eq 'aangemaakt') { 'Nieuw' } else { 'Bijgewerkt' })
      Write-Host "  klant $($a.Code) $($a.Name): $(if ($hoe -eq 'aangemaakt') { 'NIEUW aangemaakt in Exact' } else { $hoe })"
    } catch { $fout++; $m = $_.Exception.Message
      if ($m -match 'Ongeldige referentie: (Land|Provincie)') { $m += " (land in het bestand: '$("$($a.Country)".Trim())'$(if ($body -and $body.Contains('Country')) { ", naar Exact: '$($body.Country)'" }))" }
      Add-Fout $f.Name "Klant" "$($a.Code) $($a.Name)" $m; Write-Host "  FOUT klant $($a.Code): $m" -ForegroundColor Red }
  }
  Write-Host "  $n klanten, $fout fout(en) $(Get-Duur $sw $n0 $t0)"
  return $fout
}

function Get-VerkoopBody($t) {
  $kop = @($t.Regels | Where-Object { $_.Klant })[0]
  $klantId = Find-Klant $kop.Klant
  if (-not $klantId) { throw "klant $($kop.Klant) bestaat niet in Exact (nog niet aangemaakt via een ACC-bestand?)" }
  $lijnen = New-Object Collections.Generic.List[object]; $cent = [decimal]0; $centLijnen = @()
  foreach ($r in @($t.Regels | Where-Object { -not $_.Klant })) {
    # Afrondingsregel (max. 3 cent, zonder btw) en geen btw-code zonder btw in deze administratie: de cent gaat naar de btw
    # van de grootste regel (zie onder), zodat het totaal en de btw gelijk zijn aan die op de factuur.
    if (-not $r.HeeftBtw -and -not $script:GeenBtw -and [math]::Abs([decimal]$r.Bedrag) -le 0.03) { $cent += [decimal]$r.Bedrag; $centLijnen += "$($r.Lijn) ($($r.GL))"; continue }
    if (-not $script:GL.ContainsKey($r.GL)) { throw "grootboekrekening $($r.GL) bestaat niet in Exact" }
    if ($r.HeeftBtw) { if (-not $script:BtwCodes.ContainsKey($r.Btw)) { throw "btw-code '$($r.Btw)' bestaat niet in Exact" }; $btw = $script:BtwCodes[$r.Btw] }
    else { if (-not $script:GeenBtw) { throw "lijn $($r.Lijn) ($($r.GL)) heeft geen btw; geen btw-code zonder btw gekend (EolGeenBtwCode in klant.psd1)" }; $btw = $script:GeenBtw }
    # Zonder btw-code zou Exact de standaard-btw van de rekening gebruiken -> altijd expliciet meegeven.
    # GDS: debet positief (factuur: omzet negatief). Exact SalesEntryLines: omzet excl. btw positief op een factuur, negatief op een creditnota.
    $l = [ordered]@{ GLAccount = $script:GL[$r.GL]; AmountFC = -$r.Bedrag; VATCode = $btw; VATAmountFC = -$r.BtwBedrag; Description = $r.Omschrijving }
    if ($r.Kostenplaats) { if (-not $script:Kostenplaatsen.ContainsKey($r.Kostenplaats)) { throw "kostenplaats $($r.Kostenplaats) bestaat niet in Exact" }; $l.CostCenter = $script:Kostenplaatsen[$r.Kostenplaats] }
    if ($r.Kostendrager) { Confirm-Kostendrager $r.Kostendrager $r.KdOmschrijving; $l.CostUnit = $r.Kostendrager }
    if ($r.Aantal) { $l.Quantity = [double]::Parse($r.Aantal, $Inv) }
    $lijnen.Add($l)
  }
  if ($cent -ne 0) {
    $grootste = @($lijnen | Where-Object { $_.VATAmountFC -ne 0 } | Sort-Object { [math]::Abs([decimal]$_.AmountFC) } -Descending)[0]
    if (-not $grootste) { throw "lijn $($centLijnen -join ', ') heeft geen btw; geen btw-code zonder btw gekend (EolGeenBtwCode in klant.psd1)" }
    $grootste.VATAmountFC = [decimal]$grootste.VATAmountFC - $cent
    Write-Host "  afronding $($cent.ToString('0.00', $Inv)) (lijn $($centLijnen -join ', ')) verwerkt in de btw van de grootste regel" -ForegroundColor DarkGray
  }
  $b = [ordered]@{ Journal = $t.Dagboek; Customer = $klantId; EntryNumber = $t.Boekstuk; Type = $t.Soort; EntryDate = $t.Datum; Currency = 'EUR'
                   Description = $kop.Omschrijving; SalesEntryLines = $lijnen.ToArray() }
  if ($kop.Order) { $b.YourRef = $kop.Order }
  if ($kop.Vervaldag) { $b.DueDate = $kop.Vervaldag }
  if ($t.Betaalconditie) { if (-not $script:Betaalcondities.ContainsKey($t.Betaalconditie)) { throw "betalingsconditie $($t.Betaalconditie) bestaat niet in Exact" }; $b.PaymentCondition = $script:Betaalcondities[$t.Betaalconditie] }
  $b
}
function Get-MemoriaalBody($t) {
  $d = [datetime]::ParseExact($t.Datum, 'yyyy-MM-dd', $Inv); $per = Get-Periode $d
  $lijnen = New-Object Collections.Generic.List[object]
  foreach ($r in $t.Regels) {
    if (-not $script:GL.ContainsKey($r.GL)) { throw "grootboekrekening $($r.GL) bestaat niet in Exact" }
    $l = [ordered]@{ GLAccount = $script:GL[$r.GL]; AmountFC = $r.Bedrag; Date = $(if ($r.Datum) { $r.Datum } else { $t.Datum }); Description = $r.Omschrijving }
    if ($r.HeeftBtw) { if (-not $script:BtwCodes.ContainsKey($r.Btw)) { throw "btw-code '$($r.Btw)' bestaat niet in Exact" }; $l.VATCode = $script:BtwCodes[$r.Btw]; $l.AmountVATFC = $r.BtwBedrag }
    elseif ($script:DagboekBtw[$t.Dagboek]) { if (-not $script:GeenBtw) { throw "dagboek $($t.Dagboek) rekent btw en lijn $($r.Lijn) heeft er geen; geen btw-code zonder btw gekend (EolGeenBtwCode)" }; $l.VATCode = $script:GeenBtw }
    if ($r.Kostenplaats) { if (-not $script:Kostenplaatsen.ContainsKey($r.Kostenplaats)) { throw "kostenplaats $($r.Kostenplaats) bestaat niet in Exact" }; $l.CostCenter = $script:Kostenplaatsen[$r.Kostenplaats] }
    if ($r.Kostendrager) { Confirm-Kostendrager $r.Kostendrager $r.KdOmschrijving; $l.CostUnit = $r.Kostendrager }
    if ($r.Klant) { $kid = Find-Klant $r.Klant; if (-not $kid) { throw "klant $($r.Klant) bestaat niet in Exact" }; $l.Account = $kid }
    if ($r.Aantal) { $l.Quantity = [double]::Parse($r.Aantal, $Inv) }
    $lijnen.Add($l)
  }
  [ordered]@{ JournalCode = $t.Dagboek; EntryNumber = $t.Boekstuk; FinancialYear = $per.Jaar; FinancialPeriod = $per.Periode; Currency = 'EUR'; GeneralJournalEntryLines = $lijnen.ToArray() }
}
# Bestaat dit boekstuk (dagboek + nummer, zelfde BOEKJAAR) al in Exact? -> EntryID of $null
# Exact nummert per dagboek per boekjaar. Het boekjaar volgt uit de perioden van de administratie en is niet altijd het
# kalenderjaar (bv. boekjaar oktober-september: december 2026 = boekjaar 2027). GeneralJournalEntries heeft FinancialYear; SalesEntries niet
# (alleen EntryDate), daar wordt het boekjaar uit de datum en de perioden afgeleid.
function Get-Boekjaar([datetime]$d) { try { "$((Get-Periode $d).Jaar)" } catch { "$($d.Year)" } }
function Find-Boeking($t) {
  $jaar = Get-Boekjaar ([datetime]::ParseExact($t.Datum, 'yyyy-MM-dd', $Inv))
  $soort = if ($t.Soort -in 20, 21) { 'V' } else { 'M' }
  if ($null -ne $script:Bestaand -and $script:BestaandDagboek.Contains("$soort|$($t.Dagboek)")) { return $script:Bestaand["$soort|$($t.Dagboek)|$($t.Boekstuk)|$jaar"] }
  if ($t.Soort -in 20, 21) {
    foreach ($e in @(Get-EolAlles "salesentry/SalesEntries?`$filter=Journal eq '$(Esc $t.Dagboek)' and EntryNumber eq $($t.Boekstuk)&`$select=EntryID,EntryDate")) {
      if ((Get-Boekjaar (ConvertFrom-EolDatum $e.EntryDate)) -eq $jaar) { return $e.EntryID }
    }
  } else {
    foreach ($e in @(Get-EolAlles "generaljournalentry/GeneralJournalEntries?`$filter=JournalCode eq '$(Esc $t.Dagboek)' and EntryNumber eq $($t.Boekstuk)&`$select=EntryID,FinancialYear")) {
      if ("$($e.FinancialYear)" -eq $jaar) { return $e.EntryID }
    }
  }
  $null
}
# Snelheid: vooraf in één keer per dagboek opvragen welke boekstukken uit dit bestand al in Exact staan (nummerbereik),
# en welke kostendragers al bestaan (per 25 codes). Zonder dit kost elke boeking en elke nieuwe kostendrager een
# aparte oproep, en Exact laat er maar 60 per minuut toe. Lukt het vooraf ophalen niet, dan per boeking zoals vroeger.
$script:Bestaand = $null; $script:BestaandDagboek = New-Object 'Collections.Generic.HashSet[string]'
function Initialize-Bestaand($lijst) {
  $script:Bestaand = @{}; $script:BestaandDagboek.Clear()
  foreach ($g in @($lijst | Group-Object { "$(if ($_.Soort -in 20, 21) { 'V' } else { 'M' })|$($_.Dagboek)" })) {
    $soort, $dagboek = $g.Name -split '\|', 2
    # Nummers in clusters (gat max. 25): één dagboek kan nummers uit verschillende reeksen hebben (bv. 811677 en 4560048);
    # één bereik daartussen zou duizenden oude boekingen ophalen.
    $nrs = @($g.Group | ForEach-Object { [int64]$_.Boekstuk } | Sort-Object -Unique); $reeksen = @(); $van = $nrs[0]; $vorig = $nrs[0]
    foreach ($x in @($nrs | Select-Object -Skip 1)) { if ($x - $vorig -gt 25) { $reeksen += , @($van, $vorig); $van = $x }; $vorig = $x }
    $reeksen += , @($van, $vorig)
    # Reeksen = één bereik per oproep; losse nummers per 20 samen ("EntryNumber eq a or EntryNumber eq b ...").
    $filters = @(foreach ($rk in $reeksen) { if ($rk[0] -ne $rk[1]) { "EntryNumber ge $($rk[0]) and EntryNumber le $($rk[1])" } })
    $los = @(foreach ($rk in $reeksen) { if ($rk[0] -eq $rk[1]) { $rk[0] } })
    for ($i = 0; $i -lt $los.Count; $i += 20) { $filters += '(' + (($los[$i..([math]::Min($i + 19, $los.Count - 1))] | ForEach-Object { "EntryNumber eq $_" }) -join ' or ') + ')' }
    try {
      foreach ($bereik in $filters) {
        if ($soort -eq 'V') {
          foreach ($e in @(Get-EolAlles "salesentry/SalesEntries?`$filter=Journal eq '$(Esc $dagboek)' and $bereik&`$select=EntryID,EntryNumber,EntryDate")) {
            $script:Bestaand["V|$dagboek|$($e.EntryNumber)|$(Get-Boekjaar (ConvertFrom-EolDatum $e.EntryDate))"] = $e.EntryID }
        } else {
          foreach ($e in @(Get-EolAlles "generaljournalentry/GeneralJournalEntries?`$filter=JournalCode eq '$(Esc $dagboek)' and $bereik&`$select=EntryID,EntryNumber,FinancialYear")) {
            $script:Bestaand["M|$dagboek|$($e.EntryNumber)|$($e.FinancialYear)"] = $e.EntryID }
        }
      }
      [void]$script:BestaandDagboek.Add($g.Name)
    } catch { Write-Host "  (bestaande boekingen dagboek $dagboek vooraf ophalen lukte niet, per boeking: $($_.Exception.Message))" -ForegroundColor DarkYellow }
  }
  $codes = @($lijst | ForEach-Object { $_.Regels } | ForEach-Object { $_.Kostendrager } | Where-Object { $_ -and -not $script:Kostendragers.Contains($_) } | Sort-Object -Unique)
  for ($i = 0; $i -lt $codes.Count; $i += 25) {
    $deel = $codes[$i..([math]::Min($i + 24, $codes.Count - 1))]
    try {
      foreach ($c in @(Get-EolAlles "hrm/Costunits?`$filter=$(($deel | ForEach-Object { "Code eq '$(Esc $_)'" }) -join ' or ')&`$select=Code")) {
        [void]$script:Kostendragers.Add("$($c.Code)"); if (-not $Proef) { Add-Content -Path $KdCache -Value "$($c.Code)" -Encoding UTF8 } }
      foreach ($c in $deel) { if (-not $script:Kostendragers.Contains($c)) { [void]$script:KdNieuw.Add($c) } }
    } catch { Write-Host "  (kostendragers vooraf ophalen lukte niet: $($_.Exception.Message))" -ForegroundColor DarkYellow; break }
  }
}
function Invoke-MutBestand($f) {
  $fout = 0; $n = 0; $nieuw = 0; $al = 0; $sw = [Diagnostics.Stopwatch]::StartNew(); $n0 = $script:ApiN; $t0 = $script:ApiSw.Elapsed.TotalSeconds
  $transacties = @(Read-MutBestand $f.FullName)
  Write-Stap $f.Name 0 $transacties.Count 'boeking'
  if (-not $Offline) { Initialize-Bestaand $transacties }
  foreach ($t in $transacties) {
    $n++; if ($n % 5 -eq 0) { Write-Stap $f.Name $n $transacties.Count 'boeking' } $sleutel = "$Voor$($t.Dagboek)-$($t.Boekstuk)-$($t.Datum.Substring(0,4))"
    $soortNaam = if ($t.Soort -in 20, 21) { 'Verkoop' } else { 'Memoriaal' }
    try {
      # Al geboekt bij een vorige run (bv. bestand dat bleef staan door een fout op een andere boeking): stil overslaan,
      # nog vóór de controle, zodat het nooit een fout geeft.
      if (-not $Offline -and $script:Geboekt.ContainsKey("$soortNaam|$sleutel")) { $al++; continue }
      $p = @(Test-Boeking $t); if ($p.Count) { throw ($p -join '; ') }
      if ($Offline) {   # body opbouwen met fictieve Exact-id's, zodat je kan zien wat er verstuurd zou worden
        Set-OfflineCodes $t
        $body = if ($soortNaam -eq 'Verkoop') { Get-VerkoopBody $t } else { Get-MemoriaalBody $t }
        $script:OfflineJson.Add([pscustomobject]@{ Bestand = $f.Name; Soort = $soortNaam; Sleutel = $sleutel; Body = $body }); $nieuw++; continue }
      $body = if ($soortNaam -eq 'Verkoop') { Get-VerkoopBody $t } else { Get-MemoriaalBody $t }
      $bestaand = Find-Boeking $t
      if ($bestaand) {
        $al++
        if (-not $Proef) { Add-Register $soortNaam $sleutel $bestaand $f.Name 'stond al in Exact' }
        Write-Host "  $soortNaam $sleutel stond al in Exact"; continue
      }
      if ($Proef) {
        if ($n -le 2 -or $nieuw -eq 0) { Write-Host "  (proef) $soortNaam ${sleutel}:`n$(($body | ConvertTo-Json -Depth 6))" -ForegroundColor DarkGray }
        $script:ProefJson.Add([pscustomobject]@{ Bestand = $f.Name; Dealer = $Dealer; Administratie = $Divisie; Soort = $soortNaam; Sleutel = $sleutel; Datum = $t.Datum; Dagboek = $t.Dagboek; Body = $body })
        $nieuw++; continue
      }
      $r = if ($soortNaam -eq 'Verkoop') { Invoke-Eol POST 'salesentry/SalesEntries' $body } else { Invoke-Eol POST 'generaljournalentry/GeneralJournalEntries' $body }
      Add-Register $soortNaam $sleutel $r.d.EntryID $f.Name 'geboekt'
      $nieuw++; Write-Host "  $soortNaam $sleutel geboekt"
    } catch { $fout++; Add-Fout $f.Name $soortNaam "$sleutel (type $($t.Soort))" $_.Exception.Message; Write-Host "  FOUT $soortNaam ${sleutel}: $($_.Exception.Message)" -ForegroundColor Red }
    if ($script:DagRest -and $script:DagRest -lt 100) { Add-Fout $f.Name "Algemeen" "" "Daglimiet van de Exact API bijna bereikt (nog $($script:DagRest)); gestopt, de rest volgt morgen."; $fout++; break }
  }
  Write-Host "  $n boekingen: $nieuw $(if ($Proef -or $Offline) { 'te boeken' } else { 'geboekt' }), $al stonden al, $fout fout(en) $(Get-Duur $sw $n0 $t0)"
  return $fout
}
function Move-Verwerkt($f) {
  $doel = Join-Path $bron 'Proceeded'
  if (-not (Test-Path -LiteralPath $doel)) { New-Item -ItemType Directory $doel | Out-Null }
  $naar = Join-Path $doel $f.Name
  if (Test-Path -LiteralPath $naar) { $naar = Join-Path $doel ("{0}_{1:yyyyMMddHHmmss}{2}" -f $f.BaseName, (Get-Date), $f.Extension) }
  Move-Item -LiteralPath $f.FullName -Destination $naar
  Write-Host "  -> verplaatst naar $naar" -ForegroundColor Green
}

# ============================================================== Kredietcontrole (Exact -> GDS)
# Formaat afgeleid uit de oude EOLVolvoTrucks-tool (eExact: Account + CreditLine + OutstandingItems). Te bevestigen door Volvo.
# Creditcheck.txt = wat de oude tool echt schreef (knop "EOL to GDS", gedecompileerd + voorbeeldbestand uit 2010):
#   per klant één regel van 50 tekens: code (rechts op 10) + kredietlimiet zonder decimalen (rechts op 20)
#   + openstaand saldo met 2 decimalen, punt, geen duizendtal (rechts op 20). ANSI. Alle klanten met status C
#   (ook zonder openstaande posten: saldo 0.00) + klanten met openstaande posten; gesorteerd op code.
function Get-KredietTxt($posten, $klanten) {
  $nfi = New-Object Globalization.NumberFormatInfo; $nfi.NumberDecimalSeparator = '.'; $nfi.NumberGroupSeparator = ''
  $rij = @{}   # code -> @{ Limiet; Saldo }
  foreach ($k in @($klanten)) {
    if (-not $k -or "$($k.Status)" -ne 'C') { continue }
    $c = "$($k.Code)".Trim(); if (-not $c) { continue }
    $rij[$c] = @{ Limiet = [decimal]$(if ($k.CreditLineSales) { $k.CreditLineSales } else { 0 }); Saldo = [decimal]0 }
  }
  $perId = @{}; foreach ($k in @($klanten)) { if ($k) { $perId["$($k.ID)"] = $k } }
  foreach ($p in @($posten)) {
    if (-not $p) { continue }
    $c = "$($p.AccountCode)".Trim(); if (-not $c) { continue }
    if (-not $rij.ContainsKey($c)) { $k = $perId["$($p.AccountId)"]; $rij[$c] = @{ Limiet = [decimal]$(if ($k -and $k.CreditLineSales) { $k.CreditLineSales } else { 0 }); Saldo = [decimal]0 } }
    $rij[$c].Saldo += [decimal]$p.Amount
  }
  , @(foreach ($c in @($rij.Keys | Sort-Object)) {
    $nfi.NumberDecimalDigits = 0; $l = ([Math]::Round($rij[$c].Limiet, 0, [MidpointRounding]::AwayFromZero)).ToString('N', $nfi)
    $nfi.NumberDecimalDigits = 2; $s = $rij[$c].Saldo.ToString('N', $nfi)
    $c.PadLeft(10) + $l.PadLeft(20) + $s.PadLeft(20)
  })
}
function Export-Krediet {
  $doelMap = "$($cfg.EolKredietMap)"; if (-not $doelMap -and -not ($Krediet -and $Proef)) { Write-Host 'Kredietcontrole: EolKredietMap niet ingevuld, overgeslagen.'; return }   # proef vanuit het programma: ook zonder map (schrijft in werk\)
  $staat = Join-Path $root "archief\eol_krediet_laatste$(if ($Meerdere) { "-$Dealer" }).txt"
  if (-not $Krediet) {
    $uur = if ($cfg.EolKredietUur -ne $null) { [int]$cfg.EolKredietUur } else { 6 }
    if ((Get-Date).Hour -lt $uur) { return }
    if ((Test-Path $staat) -and (Get-Content $staat -Raw).Trim() -eq (Get-Date -Format 'yyyy-MM-dd')) { return }
  }
  $script:Stap = 'Kredietcontrole-export'
  Write-Host "`n== Kredietcontrole: openstaande posten naar $doelMap" -ForegroundColor Cyan
  $posten = @(Get-EolAlles 'read/financial/ReceivablesList?$select=AccountId,AccountCode,AccountName,Amount,CurrencyCode,Description,DueDate,InvoiceDate,EntryNumber,InvoiceNumber,YourRef')
  $klanten = @{}; foreach ($a in Get-EolAlles "crm/Accounts?`$filter=IsSales eq true&`$select=ID,Code,Name,Status,SearchCode,CreditLineSales") { $klanten["$($a.ID)"] = $a }
  $x = New-Object Xml.XmlDocument
  $null = $x.AppendChild($x.CreateXmlDeclaration('1.0', 'utf-8', $null))
  $e = $x.CreateElement('eExact'); $null = $x.AppendChild($e)
  $xsi = 'http://www.w3.org/2001/XMLSchema-instance'
  $at = $x.CreateAttribute('xsi', 'noNamespaceSchemaLocation', $xsi); $at.Value = 'eExact-XML.xsd'; $null = $e.Attributes.Append($at)
  $acc = $x.CreateElement('Accounts'); $null = $e.AppendChild($acc)
  function El($ouder, [string]$naam, [string]$tekst) { $n = $x.CreateElement($naam); if ($tekst) { $n.InnerText = $tekst }; $null = $ouder.AppendChild($n); $n }
  function Bedrag($v) { ([decimal]$v).ToString('0.00', $Inv) }
  foreach ($g in ($posten | Group-Object AccountId)) {
    $k = $klanten[$g.Name]; $eerste = $g.Group[0]
    $a = $x.CreateElement('Account'); $null = $acc.AppendChild($a)
    $a.SetAttribute('code', "$($eerste.AccountCode)".Trim()); $a.SetAttribute('searchcode', "$($k.SearchCode)".Trim()); $a.SetAttribute('status', "$($k.Status)")
    $null = El $a 'Name' "$($eerste.AccountName)"
    $null = El $a 'CreditLine' $(if ($k -and $k.CreditLineSales) { Bedrag $k.CreditLineSales } else { '0.00' })
    $oi = El $a 'OutstandingItems' $null
    foreach ($p in $g.Group) {
      $i = El $oi 'OutstandingItem' $null; $i.SetAttribute('number', "$(if ($p.InvoiceNumber) { $p.InvoiceNumber } else { $p.EntryNumber })")
      $null = El $i 'YourRef' "$($p.YourRef)"; $null = El $i 'Description' "$($p.Description)"
      $null = El $i 'InvoiceDate' $(if ($p.InvoiceDate) { (ConvertFrom-EolDatum $p.InvoiceDate).ToString('yyyy-MM-dd') } else { '' })
      $null = El $i 'DueDate' $(if ($p.DueDate) { (ConvertFrom-EolDatum $p.DueDate).ToString('yyyy-MM-dd') } else { '' })
      $c = El $i 'Currency' $null; $c.SetAttribute('code', "$($p.CurrencyCode)")
      $null = El $i 'OutstandingAmtFC' (Bedrag $p.Amount); $null = El $i 'OutstandingAmtDC' (Bedrag $p.Amount)
    }
  }
  $naam = "CRE_$(if ($Dealer -match '^\d+_\d+$') { $Dealer } else { "$($Dealer)_01" })_$(Get-Date -Format 'yyyyMMdd_HHmmss').XML"
  # daarnaast (in test, branch dev): Creditcheck.txt zoals de oude tool (knop "EOL to GDS"), zie Get-KredietTxt
  $txtNaam = if ($Meerdere) { "Creditcheck_$Dealer.txt" } else { 'Creditcheck.txt' }
  $txtRegels = Get-KredietTxt $posten @($klanten.Values)
  $ansi = [Text.Encoding]::GetEncoding(1252)
  if ($Proef) {
    $pad = Join-Path $root "werk\$naam"; $x.Save($pad); Write-Host "  (proef) $($posten.Count) posten van $(@($posten | Group-Object AccountId).Count) klanten -> $pad (niet naar GDS)"
    $p2 = Join-Path $root "werk\$txtNaam"; [IO.File]::WriteAllText($p2, (($txtRegels -join "`r`n") + "`r`n"), $ansi); Write-Host "  (proef) $($txtRegels.Count) klanten -> $p2 (niet naar GDS)"
    if ($Json) { Out-GuiJson ([pscustomobject]@{ Krediet = $true; Proef = $true; Dealer = $Dealer; Xml = $pad; Txt = $p2; Klanten = $txtRegels.Count; Posten = $posten.Count }) }
    return
  }
  if (-not (Test-Path -LiteralPath $doelMap)) { New-Item -ItemType Directory $doelMap | Out-Null }
  $tmp = Join-Path $doelMap "$naam.tmp"; $x.Save($tmp); Move-Item -LiteralPath $tmp -Destination (Join-Path $doelMap $naam)
  $tmp = Join-Path $doelMap "$txtNaam.tmp"; [IO.File]::WriteAllText($tmp, (($txtRegels -join "`r`n") + "`r`n"), $ansi); Move-Item -LiteralPath $tmp -Destination (Join-Path $doelMap $txtNaam) -Force
  Write-Host "  $($txtRegels.Count) klanten -> $txtNaam (formaat oude tool)" -ForegroundColor Green
  if ($Json) { Out-GuiJson ([pscustomobject]@{ Krediet = $true; Proef = $false; Dealer = $Dealer; Xml = (Join-Path $doelMap $naam); Txt = (Join-Path $doelMap $txtNaam); Klanten = $txtRegels.Count; Posten = $posten.Count }) }
  Set-Content -Path $staat -Value (Get-Date -Format 'yyyy-MM-dd')
  Write-Host "  $($posten.Count) openstaande posten van $(@($posten | Group-Object AccountId).Count) klanten -> $naam" -ForegroundColor Green
}

# ============================================================== Foutmail (enkel -Taak)
function Send-EolFoutmail([string]$titel, [string]$samenvatting, [string[]]$acties) {
  if (-not $Taak) { return }
  $staat = Join-Path $root 'archief\eol_foutmail.txt'
  if ((Test-Path $staat) -and ((Get-Item $staat).LastWriteTime -gt (Get-Date).AddHours(-4))) { Write-Host '(foutmail al verstuurd in de laatste 4 uur: geen nieuwe)'; return }
  $staart = ''; try { Stop-Transcript | Out-Null } catch {}; try { $staart = (Get-Content $log -Tail 40) -join "`r`n" } catch {}
  $g = [ordered]@{ Server = $env:COMPUTERNAME; Taak = 'Exact Online-koppeling GDS (eol_koppeling.ps1)'; Stap = $script:Stap; Account = "$env:USERDOMAIN\$env:USERNAME"
                   'GDS-map' = $bron; 'Exact administratie' = (($Paren | ForEach-Object { "$($_.Dealer)=$($_.Divisie)" }) -join ', '); Gestart = $script:Begin.ToString('dd-MM-yyyy HH:mm:ss'); Log = $log }
  $html = New-DmsMeldingHtml -Soort Fout -Titel $titel -Samenvatting $samenvatting -Gegevens $g -Acties $acties `
    -TabelTitel 'Fouten' -TabelKop @('Wat') -TabelRijen @($script:Fouten | Select-Object -First 40 | ForEach-Object { ,@($_) }) -Blok $staart
  if (Send-DmsMail "[$Klant AI] MISLUKT: Exact Online-koppeling op $env:COMPUTERNAME" $html -Bijlagen @($log)) { Set-Content $staat (Get-Date -Format 's') }
}

# ============================================================== Hoofdprogramma
if (-not $Lijst) { try { Start-Transcript -Path $log | Out-Null } catch {} }
$verbonden = $false
$bron = if ($Map) { $Map } elseif ($cfg.EolMap) { $cfg.EolMap } elseif ($cfg.PbidatMap) { Join-Path $cfg.PbidatMap 'EOL' } else { '' }
$code = 0
try {
  if (-not $bron) { throw 'De GDS-share is nog niet ingesteld (share, map, gebruiker en wachtwoord): programma > Instellingen > 1. GDS-share.' }
  if (-not $Offline -and -not $Lijst) {
    if (-not $cfg.EolClientId) { throw 'De Exact-app (client id) is nog niet ingesteld: programma > Instellingen > 2. Exact Online-app (of EolClientId in klant.psd1).' }
    foreach ($p in $Paren) { if (-not $p.Divisie) { throw "Exact-administratie ontbreekt voor dealer $($p.Dealer): programma > Instellingen > 4. Dealers en Exact-administraties (of EolDivisie/EolDealers in klant.psd1)." } }
  }
  if (-not $Map -and $cfg.PbidatGebruiker) {
    $script:Stap = 'Verbinden met de GDS-share'
    $f = Connect-DmsShare; if ($f) { throw $f }; $verbonden = $true
  }
  $script:Stap = 'Bestanden zoeken'
  if (-not (Test-Path -LiteralPath $bron)) { throw "GDS-map niet bereikbaar: $bron" }
  # GDS kan nog aan het schrijven zijn: op de share enkel bestanden van > 2 min. Een eigen testmap (-Map) meteen.
  $minOud = if ($Map) { (Get-Date).AddDays(1) } else { (Get-Date).AddMinutes(-2) }
  if ($Lijst -and $Toon -and $Toon.Contains('|') -and -not ($Bewerk -or $Wijzigingen)) {   # GUI: inhoud van meerdere bestanden in één keer
    $uit = foreach ($naam in @($Toon -split '\|' | Where-Object { $_.Trim() })) {
      $naam = Split-Path $naam.Trim() -Leaf
      try {
        $pad = Join-Path $bron $naam
        if (-not (Test-Path -LiteralPath $pad)) { $pad = Join-Path (Join-Path $bron 'Proceeded') $naam }
        if (-not (Test-Path -LiteralPath $pad)) { throw "Bestand niet gevonden: $naam" }
        $o = Get-ToonInhoud $pad; $o | Add-Member Bestand $naam -Force; $o
      } catch { [pscustomobject]@{ Bestand = $naam; Soort = $(if ($naam -match '^ACC_') { 'ACC' } else { 'MUT' }); Fout = $_.Exception.Message } }
    }
    Out-GuiJson ([pscustomobject]@{ Soort = 'MEER'; Bestanden = @($uit) })
    $Paren = @()
  }
  elseif ($Lijst -and $Toon) {   # GUI: inhoud van één bestand
    $pad = Join-Path $bron (Split-Path $Toon -Leaf)
    if (-not (Test-Path -LiteralPath $pad)) { $pad = Join-Path (Join-Path $bron 'Proceeded') (Split-Path $Toon -Leaf) }
    if (-not (Test-Path -LiteralPath $pad)) { throw "Bestand niet gevonden: $Toon" }
    if (($Bewerk -or $Wijzigingen) -and (Split-Path (Split-Path $pad) -Leaf) -eq 'Proceeded') { throw 'Dit bestand is al naar Exact gestuurd (map Proceeded) en kan niet meer aangepast worden.' }
    if ($Wijzigingen) {
      $wijzLijst = @(Get-Content -LiteralPath $Wijzigingen -Raw -Encoding UTF8 | ConvertFrom-Json | ForEach-Object { $_ })
      Write-Host "Bestand aanpassen: $(Split-Path $pad -Leaf) ($($wijzLijst.Count) wijziging(en))"
      Out-GuiJson (Save-BewerkWijzigingen $pad $wijzLijst)
    }
    elseif ($Bewerk) { Out-GuiJson (Get-BewerkInhoud $pad) }
    else { Out-GuiJson (Get-ToonInhoud $pad) }
    $Paren = @()
  }
  elseif ($Lijst) {   # GUI: alle ACC/MUT-bestanden met inhoud, niets verwerken
    $gekend = @{}; foreach ($p in $Paren) { $gekend[$p.Dealer] = $p.Divisie }
    $rijen = foreach ($eb in @(Get-EolBestanden $bron | Sort-Object { $_.Bestand.Name })) {
      $f = $eb.Bestand; $soort = $eb.Soort; $dl = $eb.Dealer
      $aantal = $null; $fout = ''
      try { $x = Read-EolXml $f.FullName; $aantal = if ($soort -eq 'ACC') { $x.SelectNodes('/eExact/Accounts/Account').Count } else { $x.SelectNodes('/eExact/GLTransactions/GLTransaction').Count } }
      catch { $fout = $_.Exception.Message }
      [pscustomobject]@{ Bestand = $f.Name; Soort = $soort; Dealer = $dl; Administratie = $(if ($gekend.ContainsKey($dl)) { $gekend[$dl] } else { $null }); Overslaan = ($Overslaan -contains $dl)
        Datum = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); Kb = [math]::Ceiling($f.Length / 1KB); Aantal = $aantal; TeRecent = ($f.LastWriteTime -ge $minOud); Fout = $fout }
    }
    Out-GuiJson ([pscustomobject]@{ Map = $bron; Bestanden = @($rijen) })
    $Paren = @()
  }
  if (@($Paren).Count -and @($Paren)[0].Dealer -ne '*') {   # bestanden van dealers die niet ingesteld staan: melden, niet aanraken
    $gekend = @($Paren | ForEach-Object { $_.Dealer })
    $vreemd = @(Get-EolBestanden $bron | Where-Object { $gekend -notcontains $_.Dealer -and $Overslaan -notcontains $_.Dealer } | ForEach-Object Bestand)
    if ($vreemd.Count) { Write-Host "Let op: $($vreemd.Count) bestand(en) van een dealer/vestiging zonder Exact-administratie, overgeslagen (Instellingen > 4): $(($vreemd | Select-Object -First 5 | ForEach-Object Name) -join ', ')" -ForegroundColor Yellow }
  }
  $alleBestanden = if (@($Paren).Count -and $bron -and (Test-Path -LiteralPath $bron)) { @(Get-EolBestanden $bron) } else { @() }
  foreach ($p in $Paren) {
    $Dealer = $p.Dealer; $Divisie = $p.Divisie
    if ($Meerdere) { $Voor = "$Dealer|"; $KdCache = Join-Path $root "archief\eol_kostendragers-$Divisie.txt" }
    try {
      $vanDealer = @($alleBestanden | Where-Object { $Dealer -eq '*' -or $_.Dealer -eq $Dealer })
      $acc = @($vanDealer | Where-Object Soort -eq 'ACC' | ForEach-Object Bestand | Where-Object { $_.LastWriteTime -lt $minOud } | Sort-Object Name)
      $mut = @($vanDealer | Where-Object Soort -eq 'MUT' | ForEach-Object Bestand | Where-Object { $_.LastWriteTime -lt $minOud } | Sort-Object Name)
      if ($Bestanden) {   # GUI: enkel de aangevinkte bestanden (volgorde blijft: eerst ACC, dan MUT, op naam)
        $acc = @($acc | Where-Object { $Bestanden -contains $_.Name }); $mut = @($mut | Where-Object { $Bestanden -contains $_.Name })
        if (-not ($acc.Count -or $mut.Count)) { continue }
      }
      Write-Host "`n#### Dealer $Dealer -> Exact-administratie $Divisie : $($acc.Count) ACC- en $($mut.Count) MUT-bestanden in $bron$(if ($Proef) { ' (PROEF: niets schrijven of verplaatsen)' } elseif ($Offline) { ' (OFFLINE: enkel lezen en controleren)' })" -ForegroundColor Cyan

      if (-not $Krediet -and ($acc.Count -or $mut.Count)) {
        if (-not $Offline) { $script:Stap = "Opzoektabellen (administratie $Divisie)"; Write-Stap '' 0 0 'Gegevens ophalen uit Exact'; Get-Opzoek -Volledig:($mut.Count -gt 0) -Klantcodes @(Get-Klantcodes (@($acc) + @($mut))) }
        foreach ($f in $acc) {
          $script:Stap = "Klanten $($f.Name)"; Write-Host "`n== $($f.Name)" -ForegroundColor Cyan
          try { $fout = Invoke-AccBestand $f } catch { $fout = 1; Add-Fout $f.Name 'Bestand' '' "Kon het bestand niet lezen: $($_.Exception.Message)"; Write-Host "  FOUT: $($_.Exception.Message)" -ForegroundColor Red }
          if (-not $fout -and -not $Proef -and -not $Offline) { Move-Verwerkt $f }
          $script:Resultaat.Add([pscustomobject]@{ Bestand = $f.Name; Soort = 'ACC'; Dealer = $Dealer; Fouten = [int]$fout; Verplaatst = (-not $fout -and -not $Proef -and -not $Offline) })
        }
        foreach ($f in $mut) {
          $script:Stap = "Boekingen $($f.Name)"; Write-Host "`n== $($f.Name)" -ForegroundColor Cyan
          try { $fout = Invoke-MutBestand $f } catch { $fout = 1; Add-Fout $f.Name 'Bestand' '' "Kon het bestand niet lezen: $($_.Exception.Message)"; Write-Host "  FOUT: $($_.Exception.Message)" -ForegroundColor Red }
          if (-not $fout -and -not $Proef -and -not $Offline) { Move-Verwerkt $f }
          $script:Resultaat.Add([pscustomobject]@{ Bestand = $f.Name; Soort = 'MUT'; Dealer = $Dealer; Fouten = [int]$fout; Verplaatst = (-not $fout -and -not $Proef -and -not $Offline) })
          if ($script:DagRest -and $script:DagRest -lt 100) { break }
        }
      }
      if (-not $Offline) { Export-Krediet }
    } catch {
      if (-not $Meerdere) { throw }
      # Eén dealer mislukt (bv. geen toegang tot die administratie): melden en verder met de volgende.
      Add-Fout '' 'Dealer' "$Dealer (administratie $Divisie), stap '$($script:Stap)'" $_.Exception.Message
      Write-Host "FOUT dealer $Dealer in stap '$($script:Stap)': $($_.Exception.Message)" -ForegroundColor Red
    }
    if ($script:DagRest -and $script:DagRest -lt 100) { break }
  }
  if ($Offline -and $script:OfflineJson.Count) {
    $uit = Join-Path $root "werk\eol_offline-$stempel.json"
    $script:OfflineJson | ConvertTo-Json -Depth 10 | Set-Content -Path $uit -Encoding UTF8
    Write-Host "`nOFFLINE: $($script:OfflineJson.Count) boekingen zoals ze naar Exact zouden gaan (met fictieve id's): $uit" -ForegroundColor Cyan
  }

  $nieuweKlanten = @($script:KlantLog | Where-Object Actie -eq 'Nieuw')
  if ($nieuweKlanten.Count) {
    Write-Host "`n$($nieuweKlanten.Count) nieuwe klant(en) $(if ($Proef) { 'zouden aangemaakt worden' } else { 'aangemaakt' }) in Exact:" -ForegroundColor Green
    foreach ($k in $nieuweKlanten) { Write-Host ("  $($k.Code)  $($k.Naam)  $(@($k.Postcode, $k.Gemeente, $k.Land) -join ' ')".TrimEnd()) -ForegroundColor Green }
  }
  if ($script:Fouten.Count) {
    $code = 1
    Write-Host "`n$($script:Fouten.Count) fout(en):" -ForegroundColor Red; $script:Fouten | ForEach-Object { Write-Host "  $_" -ForegroundColor Red }
    Send-EolFoutmail 'Boekingen naar Exact Online niet (volledig) gelukt' "$($script:Fouten.Count) klant(en)/boeking(en) konden niet naar Exact. Wat wel lukte, is geboekt; de bestanden met fouten blijven in de GDS-map staan en worden bij de volgende run opnieuw geprobeerd (enkel wat nog niet geboekt is)." @(
      'Lees de fouten hieronder (vaak: ontbrekende grootboekrekening, kostenplaats, btw-code of klant in Exact).',
      'Maak het ontbrekende aan in Exact Online; de volgende run (elk uur) boekt de rest automatisch.',
      "Manueel opnieuw: cd $PSScriptRoot; .\eol_koppeling.ps1",
      'Dubbel boeken kan niet: elk boekstuk wordt vooraf opgezocht in Exact en in archief\eol_geboekt.csv.')
  } else { Write-Host "`nKlaar, geen fouten." -ForegroundColor Green }
} catch {
  $code = 2
  Add-Fout "" "Algemeen" "stap $($script:Stap)" $_.Exception.Message
  Write-Host "FOUT in stap '$($script:Stap)': $($_.Exception.Message)" -ForegroundColor Red
  if ($Lijst) { Out-GuiJson ([pscustomobject]@{ Fout = $_.Exception.Message; Uitleg = (Get-FoutUitleg $_.Exception.Message) }) }
  $acties = @("Bekijk de log (bijlage) of op de server: $log")
  if ($_.Exception.Message -match 'token|aanmelding|oauth|invalid_grant') { $acties += "De Exact-aanmelding is ongeldig of verlopen (refresh token ouder dan 30 dagen of app ingetrokken). Opnieuw op de server, als de gebruiker van de taak: cd $PSScriptRoot; .\eol_koppeling.ps1 -Setup" }
  if ($script:Stap -match 'share') { $acties += 'Share-wachtwoord gewijzigd? .\zet_sharewachtwoord.ps1 (als de gebruiker van de taak)' }
  $acties += 'Er is niets verplaatst wat niet volledig geboekt was; opnieuw draaien is veilig.'
  Send-EolFoutmail "Exact Online-koppeling gestopt" "De run stopte in stap '$($script:Stap)': $($_.Exception.Message)" $acties
} finally {
  if ($verbonden) { Disconnect-DmsShare }
  if ($Gui) {
    $pj = $null; if ($Proef -and $script:ProefJson.Count) { $pj = Join-Path $root "werk\eol_proef-$stempel.json"; $script:ProefJson | ConvertTo-Json -Depth 10 | Set-Content -Path $pj -Encoding UTF8 }
    Out-GuiJson ([pscustomobject]@{ Code = $code; Proef = [bool]$Proef; Bestanden = $script:Resultaat.ToArray(); Fouten = $script:FoutObj.ToArray(); ProefBestand = $pj; Log = $log; Duur = [int]((Get-Date) - $script:Begin).TotalSeconds; DagRest = $script:DagRest; Klanten = $script:KlantLog.ToArray() })
  }
  Write-Host ("Duur: {0}{1}" -f (Format-Duur ((Get-Date) - $script:Begin).TotalSeconds), $(if ($script:DagRest) { ", Exact API nog $($script:DagRest) aanroepen vandaag" }))
  try { Stop-Transcript | Out-Null } catch {}
}
exit $code
