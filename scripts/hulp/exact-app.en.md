# Exact Online: register the app for the link

Once per customer. Do this with an Exact user who has **admin rights** on the customer's Exact licence. An external user (e.g. from the accountant) usually cannot do this.

## Steps in Exact Online

1. Sign in at [start.exactonline.be](https://start.exactonline.be).
2. Click the administration name at the top and choose **Import/Export**.
   ![Menu with Import/Export](img/exact-1-menu.png)
3. Under **Other**, choose **App registrations** (App-registraties).
   ![Other > App registrations](img/exact-2-app-registraties.png)
4. Click **New** at the top right and create the app registration:
   - Name: e.g. `ITP EOL-koppeling`
   - Redirect URI: `https://www.volvocars.com/be`
   ![App registrations overview with the New button](img/exact-3-nieuw.png)
5. Save the app. Copy the **Client ID** and the **Client secret**.
   - Enter the secret in the program right away (see below). Do not mail it and do not keep it in a file.

The screenshots come from a Dutch-language Exact; menu names may differ in English.

## In the program

1. Go to **Settings** > **2. Exact Online app**.
2. Enter the **Client ID**, the **Client secret** and the **Redirect URI**. The Redirect URI must match the one in Exact character by character (`https`, no `/` at the end).
3. Click **Save settings**.
4. Continue with **3. Sign in to Exact**.

## Not working?

- **No App registrations menu or no New button:** the user has no admin rights on the licence. Ask an administrator at the customer to create the app.
- **Error about `redirect_uri` when signing in:** the Redirect URI in the program is not exactly the same as in Exact (http or https, `/` at the end).
- **Exact App Center (apps.exactonline.com):** that is the old way. The "Register an app" tile is often greyed out there. Use the steps above.
- **Sign in from one place per Exact user.** Signing in with the same user on another PC invalidates the link here.
