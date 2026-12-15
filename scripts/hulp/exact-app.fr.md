# Exact Online : enregistrer l'app pour la liaison

Une seule fois par client. À faire avec un utilisateur Exact qui a les **droits d'administration** sur la licence Exact du client. Un utilisateur externe (p. ex. du comptable) ne peut généralement pas le faire.

## Étapes dans Exact Online

1. Connectez-vous sur [start.exactonline.be](https://start.exactonline.be).
2. Cliquez en haut sur le nom de l'administration et choisissez **Import/Export**.
   ![Menu avec Import/Export](img/exact-1-menu.png)
3. Sous **Autres**, choisissez **Enregistrements d'apps** (App-registraties).
   ![Autres > Enregistrements d'apps](img/exact-2-app-registraties.png)
4. Cliquez en haut à droite sur **Nouveau** et créez l'enregistrement :
   - Nom : p. ex. `ITP EOL-koppeling`
   - Redirect URI : `https://www.volvocars.com/be`
   ![Aperçu des enregistrements d'apps avec le bouton Nouveau](img/exact-3-nieuw.png)
5. Enregistrez l'app. Notez le **Client ID** et le **Client secret**.
   - Saisissez le secret directement dans le programme (voir ci-dessous). Ne l'envoyez pas par mail et ne le gardez pas dans un fichier.

Les captures d'écran viennent d'un Exact en néerlandais ; les menus peuvent porter un autre nom en français.

## Dans le programme

1. Allez dans **Paramètres** > **2. App Exact Online**.
2. Saisissez le **Client ID**, le **Client secret** et la **Redirect URI**. La Redirect URI doit être identique, caractère par caractère, à celle d'Exact (`https`, pas de `/` à la fin).
3. Cliquez sur **Enregistrer les paramètres**.
4. Continuez avec **3. Connexion à Exact**.

## Ça ne marche pas ?

- **Pas de menu Enregistrements d'apps ou pas de bouton Nouveau :** l'utilisateur n'a pas les droits d'administration sur la licence. Demandez à un administrateur du client de créer l'app.
- **Erreur sur `redirect_uri` à la connexion :** la Redirect URI du programme n'est pas exactement la même que dans Exact (http ou https, `/` à la fin).
- **Exact App Center (apps.exactonline.com) :** c'est l'ancienne méthode. La tuile « Enregistrer une app » y est souvent grisée. Suivez les étapes ci-dessus.
- **Un seul endroit de connexion par utilisateur Exact.** Se connecter avec le même utilisateur sur un autre PC rend la liaison ici invalide.
