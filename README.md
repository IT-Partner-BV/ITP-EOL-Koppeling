# ITP EOL-koppeling: Volvo GDS → Exact Online

Vervangt de EOLVolvoTrucks-tool van Exact (die verdwijnt). Leest de GDS-bestanden die Volvo per dealer op de share zet en boekt ze via de **Exact Online REST API**:

- `ACC_<dealer>_*.XML` → klanten (`crm/Accounts`, aanmaken of bijwerken op code), na de verwerking toont het programma welke klanten echt **nieuw** aangemaakt zijn in Exact (lijst bekijken, afdrukken, in de mail)
- `MUT_<dealer>_*.XML` → boekingen: type 20/21 verkoop (`salesentry/SalesEntries`), type 90 memoriaal (`generaljournalentry/GeneralJournalEntries`)
- geslaagd bestand → `Proceeded`; bestand met fouten blijft staan (dubbel boeken kan niet: register + opzoeking in Exact)
- optioneel: kredietcontrole Exact → GDS

Elke dealer (dealernummer in de bestandsnaam) boekt in zijn eigen Exact-administratie.

## Handleidingen

- **[Exact Online: app registreren voor de koppeling](scripts/hulp/exact-app.md)** (eenmalig per klant): [Nederlands](scripts/hulp/exact-app.md) · [Français](scripts/hulp/exact-app.fr.md) · [English](scripts/hulp/exact-app.en.md)

Dezelfde handleiding opent in het programma via **Instellingen > 2. Exact Online-app > ?** (in de taal van het programma).

## Inhoud

| Pad | Wat |
|---|---|
| `scripts/eol_koppeling.ps1` | De koppeling zelf (ook voor de geplande taak). `Get-Help .\eol_koppeling.ps1 -Full` |
| `scripts/eol_gui.ps1` | Programma met vensters voor de gebruiker: bestanden bekijken/aanvinken, proef, naar Exact, fouten met uitleg, instellingen, logboek |
| `scripts/installeer_eol.ps1` + `Installeer.cmd` | Installatievenster (taalkeuze, bijwerken van een bestaande installatie) naar `C:\Tools\<Klant>EOL` + snelkoppeling op het bureaublad |
| `scripts/eol_taal.ps1` | Vertalingen NL/FR/EN (programma, foutuitleg, mail, installer). Taal = `Taal` in `eol_instellingen.psd1`, te kiezen bij installatie en in het programma. Logboeken blijven Nederlands. Bestand UTF-8 **met BOM** houden |
| `scripts/eol_installatie.ps1` | Registratie per Windows-gebruiker (HKCU, geen admin): installatiepad + vermelding in Instellingen > Apps met versie en Verwijderen |
| `scripts/eol_aim.ps1` | AIM-rapportering (Volvo, **in test op de branch `dev`**): saldi uit Exact naar `AIM_<BM-code>_<MMJJ>.TXT` (formaat van de oude EOLtoGDS-tool) + CSV voor de Excel-rapportering. Tabblad AIM-rapport in het programma, of `eol_koppeling.ps1 -Aim` |
| `scripts/DmsAuth.ps1` | Gedeeld: share verbinden met eigen gebruiker (fout 1219), mail |
| `scripts/maak_taak_eol.ps1` | Geplande taak |
| `scripts/zet_sharewachtwoord.ps1` | Share-wachtwoord zonder GUI |
| `scripts/eol_update.ps1` | Werkt een installatie bij naar een nieuwe versie (gestart vanuit het programma) |
| `scripts/hulp/` | Handleidingen in Markdown (`<naam>.md` = NL, `<naam>.fr.md`, `<naam>.en.md`) + afbeeldingen in `img/`. Het programma toont ze opgemaakt; geen klantnamen in schermafbeeldingen (repo is publiek) |
| `scripts/versie.txt` | Versienummer van deze versie |
| `bouw_pakket.ps1` | Maakt het eerste installatiepakket voor een klant (met zijn `klant.psd1`) |
| `publiceer_release.ps1` | Publiceert een nieuwe versie als GitHub-release |

De instellingen per klant (`klant.psd1`) staan **niet** in deze repo: ze worden bij de klant bewaard en lokaal in `klanten/` (genegeerd door git).

## AIM-rapport (Volvo) - in test

Vervangt het AIM-deel van de oude EOLtoGDS-tool. Enkel lezen in Exact, er wordt niets geboekt.

- Instellingen per Exact-administratie (tabblad AIM-rapport, bewaard in `eol_instellingen.psd1` als `AimAdmins`): BM-code, dagboeken INI/CLA/CON, sleutellengte (12), munt (EUR).
- Gegevens: `financial/ReportingBalance` (saldi per rekening/kostenplaats/periode) en voor rekeningen 8xxxxx `bulk/Financial/TransactionLines` (dagboek nodig).
- Sleutel per regel, zoals de oude tool: beginsaldo (type 10/328) en rekeningen 1-5 = `<rekening>XXXXXX`; 8xxxxx = `<rekening><kp|XXX><INI|CLA|CON|G/L>`; andere = `<rekening><kp|XXX>XXX` (kp = eerste 3 tekens van de kostenplaats).
- Bestand (ANSI): `AA<BM> <MMJJ> ,<sleutellengte><munt>`, regels `<sleutel><bedrag 22 rechts, 1.234,56><teken - of spatie>`, `XX<BM> <MMJJ>`. Debet = positief.
- Opdrachtregel: `.\eol_koppeling.ps1 -AimJaren -AimDivisie 123456` en `.\eol_koppeling.ps1 -Aim -AimDivisie 123456 -AimJaar 2026 -AimVan 1 -AimTot 9 [-AimPeriode 0326] [-AimMap D:\AIM]`
## Kredietcontrole (Exact -> GDS) - Creditcheck.txt in test

De knop "EOL to GDS" van de oude tool schreef `Creditcheck.txt` naar de credit-map op de GDS-share: per klant één regel van 50 tekens,
code (rechts op 10) + kredietlimiet zonder decimalen (rechts op 20) + openstaand saldo `1234.56` (rechts op 20), ANSI, gesorteerd op code.
Alle klanten met status C, ook zonder openstaande posten. `Export-Krediet` schrijft dat bestand nu **naast** de bestaande `CRE_*.XML`
(met meerdere dealers: `Creditcheck_<dealer>.txt`). Welk formaat GDS echt inleest, moet nog bevestigd worden.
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
