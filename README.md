# Microsoft 365 vers mailcow

Scripts pour préparer une messagerie de secours [mailcow](https://mailcow.email/) quand Microsoft 365 est bloqué ou piraté. Ils copient la liste de vos boîtes dans mailcow, ouvrent les boîtes le jour de la crise, puis ramènent les messages dans Microsoft 365.

![Boîtes créées dans mailcow par le script](captures/mailcow-boites-microsoft-365.png)

*Entreprise et adresses fictives.*

> Version 0.2, encore en essai. Voir [ce qui a été testé](#ce-qui-a-été-testé) avant de compter dessus.

**Tutoriel complet :** [NIS 2 : préparer une messagerie de secours si Microsoft 365 est en panne ou piraté](https://www.gabinhocity.eu/messagerie-secours-microsoft-365-mailcow/) (en ligne à partir du 1er février 2027).

## Contenu

| Fichier | Où le lancer | Rôle |
| --- | --- | --- |
| `Secours-Messagerie.ps1` | Poste Windows d'administration | Lit Microsoft 365, crée les boîtes, alias, boîtes partagées et listes dans mailcow, ouvre et referme les boîtes |
| `reglages.psd1` | À côté du script | Adresse de mailcow, domaines, taille des boîtes |
| `Preparer-Retour.ps1` | Poste Windows d'administration | Donne, puis retire, l'accès nécessaire au retour des messages |
| `ramener-mails.sh` | Serveur mailcow, en root | Copie les messages vers Microsoft 365, dans un dossier « Courrier de secours » |
| `retour.conf` | À côté de `ramener-mails.sh` | Identifiants de l'application Entra ID |

## Ce que font les scripts, et ce qu'ils ne font pas

- La copie de la liste ne modifie rien dans Microsoft 365 et ne supprime rien dans mailcow.
- Les boîtes sont créées fermées. Elles reçoivent le courrier, mais personne ne peut s'y connecter avant `Activer`.
- Une boîte disparue de Microsoft 365 est signalée et gardée dans mailcow.
- Les anciens messages, les agendas et les mots de passe ne sont pas copiés.
- Au retour, la corbeille, les indésirables et les brouillons ne sont pas copiés. Rien n'est supprimé, d'un côté comme de l'autre.
- Le changement du MX et le reste du DNS se font à la main.

## Prérequis

- Un serveur mailcow et une clé d'API en lecture et écriture, limitée à l'adresse IP du poste d'administration.
- Windows avec PowerShell 5.1 et le module Exchange de Microsoft :

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
```

- Un compte avec le rôle Lecteur général pour la copie de la liste, et un administrateur Exchange pour le retour des messages.

## Préparer le secours

Téléchargez le dépôt avec **Code > Download ZIP**, décompressez-le et remplissez `reglages.psd1`.

```powershell
.\Secours-Messagerie.ps1 Cle                        # enregistre la clé d'API, chiffrée pour votre compte Windows
.\Secours-Messagerie.ps1 Lire                       # lit Microsoft 365, sans toucher à mailcow
.\Secours-Messagerie.ps1 Synchroniser -Simulation   # montre ce qui serait créé
.\Secours-Messagerie.ps1 Synchroniser               # crée ce qui manque
```

## Le jour de la crise

```powershell
.\Secours-Messagerie.ps1 Activer      # ouvre les boîtes et écrit la feuille des mots de passe
.\Secours-Messagerie.ps1 Desactiver   # referme les boîtes, une fois la crise terminée
```

La feuille des mots de passe est un fichier CSV en clair. Imprimez-la, puis supprimez le fichier.

## Ramener les messages

Créez dans Entra ID une application avec l'autorisation d'application `IMAP.AccessAsApp` d'Office 365 Exchange Online, le consentement de l'administrateur et un secret de courte durée. L'ID d'objet à donner est celui d'**Applications d'entreprise**, différent de celui d'Inscriptions d'applications.

```powershell
.\Preparer-Retour.ps1 Autoriser -Application <ID d'application> -Objet <ID d'objet>
```

Sur le serveur mailcow, remplissez `retour.conf` et enregistrez le secret dans `/root/secret-retour.txt`, lisible par root seulement.

```bash
install -m 600 /dev/null /root/secret-retour.txt
nano /root/secret-retour.txt
./ramener-mails.sh --lister
./ramener-mails.sh --simulation
./ramener-mails.sh claire@exemple.fr   # une seule boîte pour vérifier
./ramener-mails.sh                     # toutes les boîtes
```

![Sortie de ramener-mails.sh avec le nombre de messages copiés](captures/ramener-mails-messagerie-secours.png)

Le script peut être relancé sans créer de doublons.

Deux délais à connaître côté Microsoft :

- `AADServicePrincipalNotFound` dans `Preparer-Retour.ps1` veut dire que l'application vient d'être créée. Attendez une minute et recommencez.
- `ÉCHEC (code 162)` dans `ramener-mails.sh` veut dire que l'accès à la boîte n'est pas encore actif. Il a fallu 8 minutes dans notre essai.

**L'application peut lire et modifier toutes les boîtes autorisées.** Une fois la copie vérifiée, lancez `.\Preparer-Retour.ps1 Retirer`, supprimez l'application dans Entra ID et effacez le secret du serveur.

## Ce qui a été testé

Essais du 30 décembre 2026 avec mailcow 2026-12b sur Debian 13.

| Essai | Résultat |
| --- | --- |
| Lecture d'une vraie organisation Microsoft 365 (5 boîtes, 4 groupes), puis création dans mailcow | Réussi, avec un compte administrateur général |
| Alias, boîtes partagées et listes de distribution | Réussi avec des données fictives, pas encore avec une vraie organisation |
| Bascule du MX, réception et envoi | Réussi dans un réseau isolé, avec un domaine fictif |
| Retour des messages vers un serveur IMAP de test | Réussi, second passage sans doublon |
| Retour des messages vers Exchange Online | Réussi sur une vraie boîte : 5 messages sur 5, second passage sans doublon, puis retrait des accès. Pas encore essayé sur beaucoup de boîtes |
| Tâche planifiée avec certificat, compte Lecteur général seul | Pas encore essayé |

Faites un essai complet avec un domaine de test avant d'en dépendre.

## Fichiers à ne pas publier

`derniere-lecture.json`, `cle-api.dat`, `mots-de-passe-*.csv`, `retour-etat.json`, `secret-retour.txt` et les journaux contiennent des adresses ou des accès. Ne les joignez pas à un ticket GitHub.

## Licence

[MIT](LICENSE). Ce projet n'est lié ni à Microsoft, ni à mailcow.

Créé par [gabinhocity](https://www.gabinhocity.eu/)
