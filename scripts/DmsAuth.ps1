<#
  Gedeelde aanmelding voor de DMS-agent-scripts (dot-source: . (Join-Path $PSScriptRoot 'DmsAuth.ps1')).
  Geen modules nodig; werkt in Windows PowerShell 5.1 en PowerShell 7.

  Get-DmsToken -Scope <resource>/.default -Methode Certificaat|Secret|DeviceCode|Auto
    Certificaat : app-registratie ($cfg.AppId) + certificaat ($cfg.CertThumbprint) in LocalMachine\My of CurrentUser\My
    Secret      : app-registratie + DPAPI-secret in %APPDATA%\DmsAgent\<prefix>-app.xml
    DeviceCode  : persoonsaccount; het token blijft in de PowerShell-sessie (ISE) bewaard
    Auto        : Certificaat als er een thumbprint is, anders Secret als dat bestand bestaat, anders DeviceCode
  Verwacht $cfg (inhoud van klant.psd1) in de aanroepende scope.
#>
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

function ConvertTo-B64Url([byte[]]$b) { [Convert]::ToBase64String($b).TrimEnd('=').Replace('+','-').Replace('/','_') }

function Resolve-DmsMethode([string]$Methode) {
  if ($Methode -and $Methode -ne 'Auto') { return $Methode }
  $pf = if ($cfg.Prefix) { $cfg.Prefix } else { 'dma' }
  # Certificaat enkel als het ook op DEZE machine staat (klant.psd1 is gedeeld tussen server en pc)
  $certHier = $cfg.CertThumbprint -and (@(Get-ChildItem 'Cert:\LocalMachine\My','Cert:\CurrentUser\My' -ErrorAction SilentlyContinue | Where-Object { $_.Thumbprint -eq $cfg.CertThumbprint }).Count -gt 0)
  if ($certHier) { 'Certificaat' } elseif (Test-Path (Join-Path $env:APPDATA "DmsAgent\$pf-app.xml")) { 'Secret' } else { 'DeviceCode' }
}

function Get-DmsToken([string]$Scope, [string]$Methode = 'Auto') {
  $Methode = Resolve-DmsMethode $Methode
  $tenant = $cfg.TenantId; $tokenUrl = "https://login.microsoftonline.com/$tenant/oauth2/v2.0/token"
  switch ($Methode) {
    'Certificaat' {
      $tp = $cfg.CertThumbprint; $cert = $null
      foreach ($store in 'Cert:\LocalMachine\My','Cert:\CurrentUser\My') {
        $c = Get-ChildItem $store -ErrorAction SilentlyContinue | Where-Object { $_.Thumbprint -eq $tp } | Select-Object -First 1
        if ($c) { $cert = $c; break } }
      if (-not $cert) { throw "Certificaat $tp niet gevonden in LocalMachine\My of CurrentUser\My" }
      $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
      if (-not $rsa) { throw "Geen toegang tot de private sleutel van certificaat $tp (rechten voor deze gebruiker?)" }
      $nu = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
      $kop = @{ alg = 'RS256'; typ = 'JWT'; x5t = (ConvertTo-B64Url $cert.GetCertHash()) } | ConvertTo-Json -Compress
      $pl  = @{ aud = $tokenUrl; iss = $cfg.AppId; sub = $cfg.AppId; jti = [guid]::NewGuid().ToString(); nbf = $nu - 60; exp = $nu + 600 } | ConvertTo-Json -Compress
      $teken = (ConvertTo-B64Url ([Text.Encoding]::UTF8.GetBytes($kop))) + '.' + (ConvertTo-B64Url ([Text.Encoding]::UTF8.GetBytes($pl)))
      $sig = $rsa.SignData([Text.Encoding]::UTF8.GetBytes($teken), [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
      return Invoke-RestMethod -Method POST $tokenUrl -Body @{ client_id = $cfg.AppId; grant_type = 'client_credentials'; scope = $Scope
        client_assertion_type = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'; client_assertion = "$teken.$(ConvertTo-B64Url $sig)" }
    }
    'Secret' {
      $pf = if ($cfg.Prefix) { $cfg.Prefix } else { 'dma' }
      $cred = Import-Clixml (Join-Path $env:APPDATA "DmsAgent\$pf-app.xml")
      return Invoke-RestMethod -Method POST $tokenUrl -Body @{ client_id = $cred.UserName; client_secret = $cred.GetNetworkCredential().Password
        grant_type = 'client_credentials'; scope = $Scope }
    }
    'DeviceCode' {
      # Publieke client van Azure PowerShell (dezelfde die Connect-AzAccount gebruikt)
      $cid = '1950a258-227b-4e31-a9cf-717495945fc2'; $base = "https://login.microsoftonline.com/$tenant/oauth2/v2.0"
      if (-not $global:DmsDeviceTokens) { $global:DmsDeviceTokens = @{} }
      $oud = $global:DmsDeviceTokens[$Scope]
      if ($oud) {
        if ((Get-Date) -lt $oud.Vervalt.AddMinutes(-5)) { return $oud.Antwoord }
        try { $r = Invoke-RestMethod -Method POST "$base/token" -Body @{ client_id = $cid; grant_type = 'refresh_token'; refresh_token = $oud.Antwoord.refresh_token; scope = "$Scope offline_access" }
              $global:DmsDeviceTokens[$Scope] = @{ Antwoord = $r; Vervalt = (Get-Date).AddSeconds($r.expires_in) }; return $r } catch {}
      }
      if (-not [Environment]::UserInteractive) { throw 'Device code is niet mogelijk in een geplande taak: gebruik een certificaat (maak_certificaat.ps1).' }
      $dc = Invoke-RestMethod -Method POST "$base/devicecode" -Body @{ client_id = $cid; scope = "$Scope offline_access" }
      Write-Host $dc.message -ForegroundColor Yellow
      $tot = (Get-Date).AddSeconds($dc.expires_in)
      while ((Get-Date) -lt $tot) {
        Start-Sleep -Seconds ([int]$dc.interval)
        try { $r = Invoke-RestMethod -Method POST "$base/token" -Body @{ client_id = $cid; grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; device_code = $dc.device_code }
              $global:DmsDeviceTokens[$Scope] = @{ Antwoord = $r; Vervalt = (Get-Date).AddSeconds($r.expires_in) }; return $r }
        catch { if ("$($_.ErrorDetails.Message)" -notmatch 'authorization_pending|slow_down') { throw } }
      }
      throw 'Device code verlopen'
    }
    default { throw "Onbekende aanmeldmethode: $Methode" }
  }
}

# Mail via Microsoft Graph met de app-registratie (Exchange RBAC for Applications: enkel vanuit MailVan, zie scripts\README.md).
# Instellingen in klant.psd1: MailVan (afzender-postvak), MailNaar (één of meer adressen, gescheiden door ;)
# -Tekst: platte tekst of HTML (begint met '<'). -Bijlagen: paden van bestanden (bv. de log), max. ±3 MB samen.
function Send-DmsMail([string]$Onderwerp, [string]$Tekst, [string]$Methode = 'Auto', [string[]]$Bijlagen) {
  if (-not $cfg.MailVan -or -not $cfg.MailNaar) { Write-Host "(geen mail: MailVan/MailNaar niet ingevuld in klant.psd1)" -ForegroundColor DarkYellow; return $false }
  try {
    $m = Resolve-DmsMethode $Methode; if ($m -eq 'DeviceCode') { throw 'mail vraagt een app-aanmelding (certificaat of secret)' }
    $tok = (Get-DmsToken 'https://graph.microsoft.com/.default' $m).access_token
    $naar = @("$($cfg.MailNaar)" -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | ForEach-Object { @{ emailAddress = @{ address = $_ } } })
    $soort = if ($Tekst.TrimStart().StartsWith('<')) { 'HTML' } else { 'Text' }
    $msg = @{ subject = $Onderwerp; body = @{ contentType = $soort; content = $Tekst }; toRecipients = $naar; importance = $(if ($Onderwerp -match 'MISLUKT|FOUT') { 'high' } else { 'normal' }) }
    $bij = @(foreach ($b in $Bijlagen) { if ($b -and (Test-Path -LiteralPath $b)) {
      # gedeelde leestoegang: de transcript kan nog open staan
      $fs = [IO.File]::Open($b, 'Open', 'Read', 'ReadWrite'); $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms); $fs.Close()
      if ($ms.Length -lt 3MB) { @{ '@odata.type' = '#microsoft.graph.fileAttachment'; name = (Split-Path $b -Leaf) + $(if ($b -match '\.log$') { '.txt' } else { '' }); contentType = 'text/plain'; contentBytes = [Convert]::ToBase64String($ms.ToArray()) } } } })
    if ($bij.Count) { $msg.attachments = $bij }
    $body = @{ message = $msg; saveToSentItems = $false } | ConvertTo-Json -Depth 8
    Invoke-RestMethod -Method POST "https://graph.microsoft.com/v1.0/users/$($cfg.MailVan)/sendMail" -Headers @{ Authorization = "Bearer $tok" } `
      -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($body)) | Out-Null
    Write-Host "Mail verstuurd naar $($cfg.MailNaar): $Onderwerp" -ForegroundColor Green; return $true
  } catch { Write-Warning "Mail versturen mislukt: $($_.Exception.Message) $($_.ErrorDetails.Message)"; return $false }
}

# Opgemaakte melding (HTML met inline stijlen, werkt in Outlook/Teams/webmail).
#   -Soort Fout|Waarschuwing|OK   -Titel 'Dagelijkse lading mislukt'   -Samenvatting 'wat er misliep (1-2 zinnen)'
#   -Gegevens [ordered]@{ Server = ...; Stap = ... }   -Acties @('wat te doen', ...)
#   -TabelKop @('Soort','Waarde') -TabelRijen @(@('NIEUW','W | Waarborg'), ...)   -Blok 'laatste logregels' -BlokTitel 'Log'
function New-DmsMeldingHtml {
  param([ValidateSet('Fout','Waarschuwing','OK')] [string]$Soort = 'Fout', [string]$Titel, [string]$Samenvatting,
        [System.Collections.IDictionary]$Gegevens, [string[]]$Acties, [string[]]$TabelKop, [object[]]$TabelRijen,
        [string]$TabelTitel, [string]$Blok, [string]$BlokTitel = 'Laatste regels van de log')
  function E([string]$s) { [Net.WebUtility]::HtmlEncode($s) }
  $kleur = @{ Fout = '#C62828'; Waarschuwing = '#E08A00'; OK = '#2E7D32' }[$Soort]
  $label = @{ Fout = 'FOUT'; Waarschuwing = 'LET OP'; OK = 'OK' }[$Soort]
  $klant = if ($cfg.Klant) { $cfg.Klant } else { 'DMS' }
  $f = "font-family:Segoe UI,Arial,sans-serif"
  $h = New-Object Text.StringBuilder
  [void]$h.Append("<html><body style='margin:0;padding:0;background:#F3F4F6;$f'>")
  [void]$h.Append("<table role='presentation' width='100%' cellpadding='0' cellspacing='0' style='background:#F3F4F6;padding:24px 0'><tr><td align='center'>")
  [void]$h.Append("<table role='presentation' width='640' cellpadding='0' cellspacing='0' style='max-width:640px;width:100%;background:#FFFFFF;border-radius:8px;overflow:hidden;border:1px solid #E5E7EB'>")
  # kop
  [void]$h.Append("<tr><td style='background:$kleur;padding:18px 24px;color:#FFFFFF;$f'>")
  [void]$h.Append("<div style='font-size:12px;letter-spacing:1px;opacity:.9'>$(E "$klant AI") &middot; $(E $env:COMPUTERNAME) &middot; $(Get-Date -Format 'dd-MM-yyyy HH:mm')</div>")
  [void]$h.Append("<div style='font-size:22px;font-weight:600;margin-top:4px'><span style='display:inline-block;background:rgba(255,255,255,.22);border-radius:4px;padding:1px 8px;font-size:13px;vertical-align:middle'>$label</span>&nbsp;&nbsp;$(E $Titel)</div></td></tr>")
  # samenvatting
  if ($Samenvatting) { [void]$h.Append("<tr><td style='padding:20px 24px 4px 24px;font-size:15px;line-height:1.5;color:#111827;$f'>$(E $Samenvatting)</td></tr>") }
  # gegevens
  if ($Gegevens -and $Gegevens.Count) {
    [void]$h.Append("<tr><td style='padding:12px 24px'><table role='presentation' width='100%' cellpadding='0' cellspacing='0' style='border-collapse:collapse;font-size:13px;$f'>")
    foreach ($k in $Gegevens.Keys) { [void]$h.Append("<tr><td style='padding:6px 12px 6px 0;color:#6B7280;white-space:nowrap;vertical-align:top;border-bottom:1px solid #F3F4F6;width:150px'>$(E $k)</td><td style='padding:6px 0;color:#111827;border-bottom:1px solid #F3F4F6;word-break:break-all'>$(E ([string]$Gegevens[$k]))</td></tr>") }
    [void]$h.Append("</table></td></tr>") }
  # acties
  if ($Acties) {
    [void]$h.Append("<tr><td style='padding:8px 24px'><div style='background:#FFF8E1;border-left:4px solid $kleur;padding:12px 16px;font-size:13px;color:#111827;$f'><div style='font-weight:600;margin-bottom:6px'>Wat te doen</div><ol style='margin:0;padding-left:20px'>")
    foreach ($a in $Acties) { [void]$h.Append("<li style='margin:3px 0'>$(E $a)</li>") }
    [void]$h.Append("</ol></div></td></tr>") }
  # tabel
  if ($TabelRijen) {
    [void]$h.Append("<tr><td style='padding:12px 24px'>")
    if ($TabelTitel) { [void]$h.Append("<div style='font-size:14px;font-weight:600;color:#111827;margin-bottom:6px;$f'>$(E $TabelTitel)</div>") }
    [void]$h.Append("<table role='presentation' width='100%' cellpadding='0' cellspacing='0' style='border-collapse:collapse;font-size:12px;$f'>")
    if ($TabelKop) { [void]$h.Append('<tr>'); foreach ($c in $TabelKop) { [void]$h.Append("<th align='left' style='padding:6px 8px;background:#F9FAFB;color:#374151;border-bottom:1px solid #E5E7EB'>$(E $c)</th>") }; [void]$h.Append('</tr>') }
    foreach ($r in $TabelRijen) { [void]$h.Append('<tr>'); $eerste = $true
      foreach ($c in @($r)) {
        $cel = E ([string]$c)
        if ($eerste) { $bk = switch -Regex -CaseSensitive ([string]$c) { '^NIEUW' { '#2E7D32' } '^(VERDWENEN|VERLOPEN|NOG \d+ DAGEN)' { '#C62828' } '^(GEWIJZIGD|nog \d+ dagen)' { '#E08A00' } default { '' } }
          if ($bk) { $cel = "<span style='background:$bk;color:#fff;border-radius:3px;padding:2px 6px;font-size:11px;white-space:nowrap'>$cel</span>" } }
        [void]$h.Append("<td style='padding:6px 8px;border-bottom:1px solid #F3F4F6;color:#111827;vertical-align:top'>$cel</td>"); $eerste = $false }
      [void]$h.Append('</tr>') }
    [void]$h.Append("</table></td></tr>") }
  # logblok
  if ($Blok) {
    [void]$h.Append("<tr><td style='padding:12px 24px 4px 24px;font-size:14px;font-weight:600;color:#111827;$f'>$(E $BlokTitel)</td></tr>")
    [void]$h.Append("<tr><td style='padding:4px 24px 16px 24px'><pre style='margin:0;background:#111827;color:#E5E7EB;padding:12px 14px;border-radius:6px;font-family:Consolas,Menlo,monospace;font-size:11px;line-height:1.45;white-space:pre-wrap;word-break:break-all'>$(E $Blok)</pre></td></tr>") }
  # voet
  [void]$h.Append("<tr><td style='padding:14px 24px;background:#F9FAFB;border-top:1px solid #E5E7EB;font-size:11px;color:#6B7280;$f'>Automatische melding van de $(E "$klant AI")-automatisering op $(E $env:COMPUTERNAME) (map $(E (Split-Path $PSScriptRoot -Parent))). Beheer: IT Partner.</td></tr>")
  [void]$h.Append("</table></td></tr></table></body></html>")
  $h.ToString()
}
# ---------------------------------------------------------------- Netwerkshare met een eigen gebruiker
# Waarom: de shares van verschillende dealers staan op dezelfde server, elk met een eigen gebruiker. Windows aanvaardt per aanmeldsessie maar één gebruiker per server, en een opgeslagen
# referentie (cmdkey) geldt voor de hele server. Daarom verbindt het script zelf, met de gebruiker uit klant.psd1
# (PbidatGebruiker) en het wachtwoord DPAPI-versleuteld in %APPDATA%\DmsAgent\<Prefix>-share.xml (alleen leesbaar
# voor deze Windows-gebruiker op deze machine). Een geplande taak heeft zijn eigen sessie: geen conflict met andere verbindingen.
function Get-DmsShareKluis { Join-Path $env:APPDATA "DmsAgent\$($cfg.Prefix)-share.xml" }
function Set-DmsShareWachtwoord {
  $c = Get-Credential -UserName $cfg.PbidatGebruiker -Message "Wachtwoord van $($cfg.PbidatGebruiker) voor $($cfg.PbidatMap)"
  if (-not $c) { throw 'Geannuleerd' }
  $k = Get-DmsShareKluis; New-Item -ItemType Directory -Force (Split-Path $k) | Out-Null
  $c | Export-Clixml $k
  Write-Host "Share-wachtwoord versleuteld bewaard voor $env:USERNAME in $k" -ForegroundColor Green
}
if (-not ('DmsShare' -as [type])) {
  Add-Type @'
using System; using System.Runtime.InteropServices;
public static class DmsShare {
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
  class NETRESOURCE { public int Scope; public int Type = 1; public int DisplayType; public int Usage; public string LocalName; public string RemoteName; public string Comment; public string Provider; }
  [DllImport("mpr.dll", CharSet = CharSet.Unicode)] static extern int WNetAddConnection2(NETRESOURCE nr, string pw, string user, int flags);
  [DllImport("mpr.dll", CharSet = CharSet.Unicode)] static extern int WNetCancelConnection2(string name, int flags, bool force);
  public static int Verbind(string pad, string user, string pw) { return WNetAddConnection2(new NETRESOURCE { RemoteName = pad }, pw, user, 0); }
  public static int Verbreek(string pad) { return WNetCancelConnection2(pad, 0, true); }
}
'@
}
# Opkuisen: alle verbindingen van DEZE sessie met dezelfde server sluiten (stationsletters en zonder letter), zodat een
# andere gebruiker (fout 1219) of een oude verbinding ons niet in de weg zit. Een vaste stationsletter (bv. B:) blijft
# in het profiel bewaard (geen CONNECT_UPDATE_PROFILE) en komt bij de volgende aanmelding terug.
function Clear-DmsShareVerbindingen([string]$pad) {
  $server = $pad.TrimStart('\').Split('\')[0]
  foreach ($regel in (net use 2>$null)) {
    if ($regel -match ('(?:\s([A-Za-z]:))?\s+(\\\\' + [regex]::Escape($server) + '\\\S*)')) {
      $doel = if ($Matches[1]) { $Matches[1] } else { $Matches[2] }
      $r = [DmsShare]::Verbreek($doel)
      Write-Host "Opgekuist: bestaande verbinding $doel ($($Matches[2]))$(if ($r) { " - Windows-fout $r" })" -ForegroundColor DarkYellow
    }
  }
}
# Verbindt met PbidatMap als PbidatGebruiker ingevuld is: eerst opkuisen, dan verbinden, dan nakijken of PBIDAT010 leesbaar is.
# Geeft $null terug als alles OK is, anders een foutmelding. Na het ophalen: Disconnect-DmsShare.
function Connect-DmsShare {
  if (-not $cfg.PbidatGebruiker) { return $null }
  $pad = "$($cfg.PbidatMap)".TrimEnd('\')
  # Controle na verbinden: ShareControle in klant.psd1 (standaard PBIDAT010.XLS; bv. 'EOL' voor enkel de Exact-koppeling)
  $controle = Join-Path $pad $(if ($cfg.ContainsKey('ShareControle')) { $cfg.ShareControle } else { 'PBIDAT010.XLS' })
  $k = Get-DmsShareKluis
  $opnieuw = "Vul het wachtwoord opnieuw in: in het programma via Instellingen > 1. GDS-share > 'Opslaan en verbinding testen' (of op de server: scripts\zet_sharewachtwoord.ps1). In Windows zelf hoeft niets ingesteld te worden."
  if (-not (Test-Path $k)) { return "Nog geen wachtwoord bewaard voor $($cfg.PbidatGebruiker) (Windows-gebruiker $env:USERNAME). Vul het eenmalig in: in het programma via Instellingen > 1. GDS-share > 'Opslaan en verbinding testen' (of op de server: scripts\zet_sharewachtwoord.ps1). In Windows zelf hoeft niets ingesteld te worden." }
  $c = Import-Clixml $k
  Clear-DmsShareVerbindingen $pad
  $r = [DmsShare]::Verbind($pad, $c.UserName, $c.GetNetworkCredential().Password)
  switch ($r) {
    0    { }
    1219 {
      # Nog een verbinding die net use niet toont (bv. van Verkenner). Kunnen we de bestanden lezen, dan die gebruiken.
      if (Test-Path -LiteralPath $controle) { Write-Host "Bestaande verbinding met $pad gebruikt." -ForegroundColor DarkYellow; return $null }
      return "Deze Windows-sessie blijft met een ANDERE gebruiker verbonden met dezelfde server, ook na het opkuisen (Windows-fout 1219). Werd de share zelf in Windows gekoppeld (netwerklocatie of stationsletter)? Verwijder die dan: het programma meldt zelf aan. Sluit ook Verkenner-vensters naar die server of meld af en aan; de geplande taak heeft hier geen last van." }
    86   { return "Verkeerd wachtwoord voor $($c.UserName) op $pad (Windows-fout 86). $opnieuw" }
    1326 { return "Aanmelden met $($c.UserName) op $pad geweigerd: gebruikersnaam of wachtwoord fout, of account geblokkeerd/verlopen (Windows-fout 1326). $opnieuw" }
    default { return "Verbinden met $pad als $($c.UserName) mislukt: Windows-fout $r ($((New-Object ComponentModel.Win32Exception $r).Message))" }
  }
  if (-not (Test-Path -LiteralPath $controle)) { Disconnect-DmsShare; return "Verbonden met $pad als $($c.UserName), maar $controle is er niet (leesrechten of verkeerde map?)." }
  Write-Host "Verbonden met $pad als $($c.UserName)"
  return $null
}
function Disconnect-DmsShare {
  if (-not $cfg.PbidatGebruiker) { return }
  $pad = "$($cfg.PbidatMap)".TrimEnd('\')
  $r = [DmsShare]::Verbreek($pad)
  if ($r -eq 0) { Write-Host "Verbinding met $pad gesloten" } elseif ($r -ne 2250) { Write-Host "Verbinding sluiten: Windows-fout $r" -ForegroundColor DarkYellow }   # 2250 = was al gesloten
}
