# ITP EOL-koppeling: Volvo GDS → Exact Online

Vervangt de EOLVolvoTrucks-tool van Exact (die verdwijnt). Leest de GDS-bestanden die Volvo per dealer op de share zet en boekt ze via de **Exact Online REST API**:

- `ACC_<dealer>_*.XML` → klanten (`crm/Accounts`, aanmaken of bijwerken op code), na de verwerking toont het programma welke klanten echt **nieuw** aangemaakt zijn in Exact (lijst bekijken, afdrukken, in de mail)
- `MUT_<dealer>_*.XML` → boekingen: type 20/21 verkoop (`salesentry/SalesEntries`), type 90 memoriaal (`generaljournalentry/GeneralJournalEntries`)
- geslaagd bestand → `Proceeded`; bestand met fouten blijft staan (dubbel boeken kan niet: register + opzoeking in Exact)
- optioneel: kredietcontrole Exact → GDS

Elke dealer (dealernummer in de bestandsnaam) boekt in zijn eigen Exact-administratie.

## Handleidingen

- **[Exact Online: app registreren voor de koppeling](scripts/hulp/exact-app.md)** (eenmalig per klant): [Nederlands](scripts/hulp/exact-app.md) · [Français](scripts/hulp/exact-app.fr.md) · [English](scripts/hulp/exact-app.en.md)
- **[Exact Online: (opnieuw) aanmelden](scripts/hulp/exact-aanmelden.md)** (ook als de koppeling "niet meer geldig" is): [Nederlands](scripts/hulp/exact-aanmelden.md) · [Français](scripts/hulp/exact-aanmelden.fr.md) · [English](scripts/hulp/exact-aanmelden.en.md)

De handleidingen openen ook in het programma via de knop **?** bij **Instellingen > 2. Exact Online-app** en **3. Aanmelden bij Exact** (in de taal van het programma).

## Inhoud

| Pad | Wat |
|---|---|
| `scripts/eol_koppeling.ps1` | De koppeling zelf (ook voor de geplande taak). `Get-Help .\eol_koppeling.ps1 -Full` |
| `scripts/eol_gui.ps1` | Programma met vensters voor de gebruiker: bestanden bekijken/aanvinken, proef, naar Exact, fouten met uitleg, instellingen, logboek |
| `scripts/installeer_eol.ps1` + `Installeer.cmd` | Installatievenster (taalkeuze, bijwerken van een bestaande installatie) naar `C:\Tools\<Klant>EOL` + snelkoppeling op het bureaublad |
| `scripts/eol_taal.ps1` | Vertalingen NL/FR/EN (programma, foutuitleg, mail, installer). Taal = `Taal` in `eol_instellingen.psd1`, te kiezen bij installatie en in het programma. Logboeken blijven Nederlands. Bestand UTF-8 **met BOM** houden |
| `scripts/eol_installatie.ps1` | Registratie per Windows-gebruiker (HKCU, geen admin): installatiepad + vermelding in Instellingen > Apps met versie en Verwijderen |
| `scripts/DmsAuth.ps1` | Gedeeld: share verbinden met eigen gebruiker (fout 1219), mail |
| `scripts/maak_taak_eol.ps1` | Geplande taak |
| `scripts/zet_sharewachtwoord.ps1` | Share-wachtwoord zonder GUI |
| `scripts/eol_update.ps1` | Werkt een installatie bij naar een nieuwe versie (gestart vanuit het programma) |
| `scripts/hulp/` | Handleidingen in Markdown (`<naam>.md` = NL, `<naam>.fr.md`, `<naam>.en.md`) + afbeeldingen in `img/`. Het programma toont ze opgemaakt; geen klantnamen in schermafbeeldingen (repo is publiek) |
| `scripts/versie.txt` | Versienummer van deze versie |
| `bouw_pakket.ps1` | Maakt het eerste installatiepakket voor een klant (met zijn `klant.psd1`) |
| `publiceer_release.ps1` | Publiceert een nieuwe versie als GitHub-release |

De instellingen per klant (`klant.psd1`) staan **niet** in deze repo: ze worden bij de klant bewaard en lokaal in `klanten/` (genegeerd door git).

## Geheimen

Nooit in deze repo. Client secret, Exact-tokens en share-wachtwoord staan DPAPI-versleuteld in `%APPDATA%\DmsAgent\<prefix>-eol.xml` / `<prefix>-share.xml` van de Windows-gebruiker op de server (enkel daar leesbaar). Instellingen die via het programma gewijzigd worden, gaan naar `eol_instellingen.psd1` naast `klant.psd1` (niet in git).

## Uitrollen

**Eerste installatie bij een klant:**
```powershell
.\bouw_pakket.ps1 -Klant klantnaam -Config <pad naar klant.psd1>   # -> dist\<Klant>EOL-<versie>.zip
```
Op de server: zip uitpakken → `Installeer.cmd`. Een bestaande `klant.psd1`, `logs` en `archief` blijven behouden.

**Nieuwe versie uitbrengen:**
1. `scripts/versie.txt` verhogen (bv. `1.1.0` → `1.2.0`), committen en pushen.
2. `.\publiceer_release.ps1 -Notities "- wat er nieuw is"` → GitHub-release `v1.2.0` met de zip.
3. Het programma bij elke klant ziet de nieuwe versie bij het opstarten (of via **Versie x.y.z** onderaan rechts) en vraagt of het mag bijwerken. Het downloadt de zip, controleert het SHA-256-controlegetal, maakt een backup in `backup\` en vervangt enkel `scripts\`. Uitzetten per klant: `UpdateUit = $true` in `klant.psd1`.

## Werkwijze

- Windows PowerShell 5.1 (server 2016/2019), geen modules nodig.
- Exact Online heeft geen testomgeving: altijd eerst **Proef** (niets schrijven) en per bestand werken.
- Valkuilen (5.1): parameternamen botsen met variabelen van dezelfde naam (hoofdletterongevoelig, ook `$gui` ↔ `-Gui`); `@($List[T])` → `.ToArray()`; bestanden met niet-ASCII-tekens als UTF-8 **met BOM** bewaren.
- Huisstijl: kleuren van IT Partner (navy `#1F2D6C`, goud `#DCB53F`).
