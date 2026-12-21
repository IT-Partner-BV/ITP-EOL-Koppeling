# Exact Online : se (re)connecter

Nécessaire à la première installation, puis à nouveau quand le programme indique que **la connexion avec Exact n'est plus valide**.

## Pourquoi la connexion tombe-t-elle ?

- **Exact n'autorise qu'une seule connexion avec cette app par utilisateur Exact.** Si quelqu'un se connecte avec le même utilisateur Exact dans le programme sur un autre PC (ou sous un autre utilisateur Windows), Exact révoque la connexion ici.
- La connexion n'a pas été utilisée pendant **30 jours**.
- L'enregistrement de l'app dans Exact a été supprimé ou le Client secret a été renouvelé (voir le guide *enregistrer l'app*).

Utilisez donc la connexion sur **un seul PC** et ne vous connectez pas « rapidement » sur un autre PC avec le même utilisateur Exact.

## Étapes dans le programme

1. Allez dans **Paramètres** > **3. Connexion à Exact**.
2. Cliquez sur **a. Ouvrir la page de connexion d'Exact**. Le navigateur ouvre la page de connexion d'Exact.
3. Connectez-vous avec l'utilisateur Exact de la connexion. Il doit avoir accès à toutes les administrations des concessionnaires. Si Exact demande d'autoriser l'app : choisissez **Autoriser**.
4. Après la connexion, le navigateur arrive sur le site Volvo. Copiez la **barre d'adresse complète** du navigateur (commence par `https://www.volvocars.com/be?code=...`).
5. Collez-la dans le programme sous **b.** et cliquez sur **c. Connecter**.
6. Le cadre au-dessus des boutons indique maintenant que la connexion est en ordre. Allez dans **Traiter** et traitez à nouveau les fichiers.

## Ça ne marche pas ?

- **Erreur sur `redirect_uri` :** la Redirect URI dans *2. App Exact Online* n'est pas identique, lettre pour lettre, à celle d'Exact.
- **« Code expiré » ou invalide :** le code dans la barre d'adresse n'est valable que quelques minutes et ne fonctionne qu'une fois. Recommencez à l'étape 2.
- **La connexion tombe à chaque fois :** quelqu'un d'autre se connecte avec le même utilisateur Exact. Convenez du PC sur lequel la connexion tourne, ou utilisez un utilisateur Exact séparé pour la connexion.
- Toujours une erreur : transmettez le message avec le journal à IT Partner.
