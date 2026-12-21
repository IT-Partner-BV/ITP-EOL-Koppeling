# Exact Online: (opnieuw) aanmelden

Nodig bij de eerste installatie, en opnieuw wanneer het programma meldt dat **de koppeling met Exact niet meer geldig is**.

## Waarom valt de koppeling weg?

- **Exact laat per Exact-gebruiker maar één koppeling met deze app toe.** Meldt iemand met dezelfde Exact-gebruiker aan in het programma op een andere pc (of onder een andere Windows-gebruiker), dan trekt Exact de koppeling hier in.
- De koppeling is **30 dagen** niet gebruikt.
- De app-registratie in Exact is verwijderd of het Client secret is vernieuwd (zie de handleiding *app registreren*).

Gebruik de koppeling dus op **één pc** en meld niet "even snel" aan op een andere pc met dezelfde Exact-gebruiker.

## Stappen in het programma

1. Ga naar **Instellingen** > **3. Aanmelden bij Exact**.
2. Klik op **a. Aanmeldpagina van Exact openen**. De browser opent de aanmeldpagina van Exact.
3. Meld aan met de Exact-gebruiker van de koppeling. Die moet toegang hebben tot alle administraties van de dealers. Vraagt Exact om de app toegang te geven: kies **Toestaan**.
4. Na het aanmelden komt de browser op de Volvo-site. Kopieer de **volledige adresregel** uit de browser (begint met `https://www.volvocars.com/be?code=...`).
5. Plak die in het programma bij **b.** en klik op **c. Koppelen**.
6. Het vak boven de knoppen toont nu dat de koppeling in orde is. Ga naar **Verwerken** en verwerk de bestanden opnieuw.

## Lukt het niet?

- **Fout over `redirect_uri`:** de Redirect URI in *2. Exact Online-app* is niet letter voor letter gelijk aan die in Exact.
- **"Code is verlopen" of ongeldig:** de code in de adresregel is maar enkele minuten geldig en werkt maar één keer. Begin opnieuw bij stap 2.
- **Valt de koppeling telkens opnieuw weg:** iemand anders meldt aan met dezelfde Exact-gebruiker. Spreek af op welke pc de koppeling draait, of gebruik een aparte Exact-gebruiker voor de koppeling.
- Nog steeds een fout: stuur de melding met de log door naar IT Partner.
