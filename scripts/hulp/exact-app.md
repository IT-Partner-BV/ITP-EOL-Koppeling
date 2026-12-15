# Exact Online: app registreren voor de koppeling

Eenmalig per klant. Doe dit met een Exact-gebruiker die **beheerrechten** heeft op de Exact-licentie van de klant. Een externe gebruiker (bv. van de boekhouder) kan dit meestal niet.

## Stappen in Exact Online

1. Meld aan op [start.exactonline.be](https://start.exactonline.be).
2. Klik bovenaan op de naam van de administratie en kies **Import/Export**.
   ![Menu met Import/Export](img/exact-1-menu.png)
3. Kies onder **Overige** de optie **App-registraties**.
   ![Overige > App-registraties](img/exact-2-app-registraties.png)
4. Klik rechtsboven op **Nieuw** en maak de app-registratie aan:
   - Naam: bv. `ITP EOL-koppeling`
   - Redirect URI: `https://www.volvocars.com/be`
   ![Overzicht App-registraties met de knop Nieuw](img/exact-3-nieuw.png)
5. Bewaar de app. Neem de **Client ID** en het **Client secret** over.
   - Het secret meteen in het programma invullen (zie hieronder). Niet mailen en niet in een bestand bewaren.

## In het programma

1. Ga naar **Instellingen** > **2. Exact Online-app**.
2. Vul de **Client ID**, het **Client secret** en de **Redirect URI** in. De Redirect URI moet letter voor letter gelijk zijn aan die in Exact (`https`, geen `/` op het einde).
3. Klik op **Instellingen opslaan**.
4. Ga verder met **3. Aanmelden bij Exact**.

## Lukt het niet?

- **Geen menu App-registraties of geen knop Nieuw:** de gebruiker heeft geen beheerrechten op de licentie. Laat een beheerder van de klant de app aanmaken.
- **Fout over `redirect_uri` bij het aanmelden:** de Redirect URI in het programma is niet exact gelijk aan die in Exact (http of https, `/` op het einde).
- **Exact App Center (apps.exactonline.com):** dat is de oude weg. Daar is de tegel "Een app registreren" vaak grijs. Gebruik de stappen hierboven.
- **Meld per Exact-gebruiker maar op één plaats aan.** Aanmelden met dezelfde gebruiker op een andere pc maakt de koppeling hier ongeldig.
