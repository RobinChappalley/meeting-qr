# QR de rendez-vous : partie Outlook

Quand un rdv est créé ou déplacé dans l'Outlook classique, son QR s'affiche sur l'écran de la salle d'attente.
Le programme lit Outlook et n'y modifie rien. Rien ne passe par internet, sauf si le patient choisit le QR Google.

**État : testé avec un faux calendrier, pas encore avec un vrai Outlook.**

## Première visite au cabinet

1. Copier ce dossier `outlook` sur le PC, à un endroit définitif (par ex. `Documents\QrRdv`).
   S'il vient d'un ZIP téléchargé : clic droit sur le ZIP > Propriétés > **Débloquer**, *avant* de l'extraire.
2. Mettre l'adresse du cabinet dans `config.json`.
3. Ouvrir Outlook, puis PowerShell dans ce dossier (**sans** droits administrateur) et lancer :

   ```powershell
   powershell -ExecutionPolicy RemoteSigned -File .\diagnostic.ps1
   ```

   Il confirme la version d'Outlook, liste les calendriers et attend un rdv d'essai.
   Si le bon calendrier n'est pas celui par défaut, copier son chemin dans `config.json`, en doublant les `\` :
   `"calendrier": "\\\\Fichier de données Outlook\\Calendrier"`
4. Autoriser l'écran à joindre le PC. Dans un PowerShell **administrateur**, une seule fois :

   ```powershell
   New-NetFirewallRule -DisplayName "QR rendez-vous" -Direction Inbound -Protocol TCP -LocalPort 8765 -RemoteAddress LocalSubnet -Profile Private -Action Allow
   ```

   Le diagnostic doit indiquer un réseau `Private`. Si Windows affiche quand même une question, accepter pour les réseaux **privés**.
5. Installer :

   ```powershell
   powershell -ExecutionPolicy RemoteSigned -File .\installer.ps1
   ```

   Le programme démarre avec Windows, et « Salle d'attente » apparaît sur le bureau.
6. Sur le vieux téléphone (même wifi, pas le wifi « invités ») : scanner le QR « Relier l'écran » de la page « Salle d'attente » (sans installation : `http://localhost:8765/controle`), brancher le téléphone, désactiver la mise en veille.
7. Réserver l'adresse IP du PC dans le routeur, sinon elle peut changer.

## Règles

- Le QR reste 2 minutes, plus 1 minute par rdv supplémentaire, ou jusqu'à « J'ai terminé » / « Masquer maintenant ».
- Des rdvs créés à la suite avec **exactement le même titre** sont regroupés (Précédent / Suivant), majuscules et espaces mis à part.
- Un rdv pour un autre patient **attend** que le premier ait touché « J'ai terminé », ou que son temps soit écoulé.
- Ignorés : « Privé », journées entières, plus de 3 heures, rdvs passés.
- Un rdv supprimé dans Outlook disparaît de l'écran.
- Le titre Outlook n'est jamais affiché, envoyé ni enregistré.
- Pendant l'affichage, tout appareil du même réseau peut voir la date et l'heure, sans nom.

## Limites connues

- Séries Outlook : jusqu'à 12 dates affichées à la création, un QR par date. Déplacer une séance d'une série n'affiche rien.
- Outlook doit être ouvert. Le nouvel Outlook n'est pas pris en charge.
- Un rdv déplacé donne un nouveau QR : le patient doit supprimer l'ancien rdv lui-même.

## En cas de problème

- Journal : `%LOCALAPPDATA%\QrRdv\journal.txt` (sans nom de patient).
- Tout retirer : `powershell -ExecutionPolicy RemoteSigned -File .\installer.ps1 -Desinstaller`
- Tests : `powershell -ExecutionPolicy RemoteSigned -File .\tests\tests.ps1`

`qrcode.js` : QR Code Generator 1.4.4, Kazuhiko Arase, licence MIT.
