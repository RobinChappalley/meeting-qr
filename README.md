# QR de rendez-vous

Des patients notent mal leurs rendez-vous. Ici, dès que le physiothérapeute crée un rdv dans Outlook, un QR s'affiche dans la salle d'attente. Le patient le scanne, et le rdv s'ajoute à son agenda.

**[Essayer avec son téléphone](https://robinchappalley.github.io/meeting-qr/)** : un rdv fictif pour le lendemain à 14:30, sans rien installer. À ouvrir sur un ordinateur ou un second téléphone.

## Comment ça marche

```
Outlook classique ──> programme sur le PC ──> écran de la salle d'attente ──> téléphone du patient
                      (PowerShell)            (vieux téléphone, même wifi)    (scan du QR)
```

- Le programme lit le calendrier Outlook, sans rien y modifier.
- L'écran est une page web servie par le PC. N'importe quel appareil avec un navigateur convient.
- Le patient choisit : calendrier du téléphone, Google Agenda, ou recopie à la main.
- Le nom du patient n'est jamais affiché ni envoyé. Tout reste sur le réseau du cabinet, sauf si le patient choisit Google Agenda.

## Installer au cabinet

Il faut Windows et l'**Outlook classique** (onglet « Fichier » en haut à gauche). Le nouvel Outlook n'est pas pris en charge.
Marche à suivre, règles d'affichage et dépannage : **[outlook/README.md](outlook/README.md)**.

## Contenu du dépôt

| Fichier | Rôle |
|---|---|
| `index.html` | Page d'essai publique (GitHub Pages) |
| `outlook/ecran.html` | Écran de la salle d'attente, utilisé au cabinet **et** par la page d'essai (`?demo`) |
| `outlook/controle.html` | Page de contrôle sur le PC |
| `outlook/config.json` | Réglages : titre, adresse, durée d'affichage |
| `outlook/demarrer.ps1`, `fonctions.ps1` | Le programme |
| `outlook/diagnostic.ps1`, `installer.ps1` | Vérification et installation |
| `outlook/tests/` | Tests, avec un faux calendrier |

## Téléphones essayés

| Téléphone | Agenda | Résultat |
|---|---|---|
| iPhone 17 | Calendrier de l'iPhone | Fonctionne |
| Samsung, autres Android | | À tester |

## Développer

La page d'essai se lance avec un serveur local, par exemple `python3 -m http.server`, puis `http://localhost:8000`.
Les tests tournent sous Windows, ou avec PowerShell 7 sur Mac et Linux : `pwsh outlook/tests/tests.ps1`

`outlook/qrcode.js` : [QR Code Generator](https://github.com/kazuhikoarase/qrcode-generator) de Kazuhiko Arase, licence MIT.
