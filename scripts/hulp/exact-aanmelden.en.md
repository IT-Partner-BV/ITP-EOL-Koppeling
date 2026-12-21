# Exact Online: signing in (again)

Needed at the first installation, and again when the program reports that **the connection with Exact is no longer valid**.

## Why does the connection drop?

- **Exact allows only one connection with this app per Exact user.** If someone signs in with the same Exact user in the program on another PC (or under another Windows user), Exact revokes the connection here.
- The connection was not used for **30 days**.
- The app registration in Exact was deleted or the Client secret was renewed (see the guide *registering the app*).

So use the connection on **one PC** and do not sign in "quickly" on another PC with the same Exact user.

## Steps in the program

1. Go to **Settings** > **3. Sign in to Exact**.
2. Click **a. Open the Exact sign-in page**. The browser opens the Exact sign-in page.
3. Sign in with the Exact user of the connection. It needs access to all dealer administrations. If Exact asks to allow the app: choose **Allow**.
4. After signing in, the browser lands on the Volvo site. Copy the **complete address bar** from the browser (starts with `https://www.volvocars.com/be?code=...`).
5. Paste it in the program under **b.** and click **c. Connect**.
6. The box above the buttons now shows that the connection is OK. Go to **Process** and process the files again.

## Still not working?

- **Error about `redirect_uri`:** the Redirect URI in *2. Exact Online app* is not identical, letter for letter, to the one in Exact.
- **"Code expired" or invalid:** the code in the address bar is valid for only a few minutes and works only once. Start again at step 2.
- **The connection keeps dropping:** someone else signs in with the same Exact user. Agree on which PC runs the connection, or use a separate Exact user for the connection.
- Still an error: forward the message with the log to IT Partner.
