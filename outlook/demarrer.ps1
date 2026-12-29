# Programme principal : surveille le calendrier Outlook et sert l'écran de la salle d'attente.
# Il lit Outlook et n'y modifie rien.
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'fonctions.ps1')

$donnees = Join-Path $env:LOCALAPPDATA 'QrRdv'
[void](New-Item -ItemType Directory -Force $donnees)
$journal = Join-Path $donnees 'journal.txt'
if ((Test-Path $journal) -and (Get-Item $journal).Length -gt 1MB) { Remove-Item $journal }
function Write-Journal([string]$Texte) {
    $l = '{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $Texte
    Write-Host $l
    try { Add-Content -Path $journal -Value $l -Encoding UTF8 } catch { }
}

$premier = $false
$verrou = New-Object Threading.Mutex($true, 'Local\QrRdvSalleAttente', [ref]$premier)
if (-not $premier) { Write-Host 'Le programme tourne déjà.'; exit }

try {
    $config = Get-Config (Join-Path $PSScriptRoot 'config.json')
    $etat = New-Etat
    $clients = New-Object Collections.ArrayList
    $ecoute = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Any, [int]$config.port)
    $ecoute.Start()
    Write-Journal "Démarré. Écran : $((Get-Adresses $config.port) -join ' ou ')"
} catch { Write-Journal "Démarrage impossible : $($_.Exception.Message)"; exit 1 }

$outlook = $null; $suivi = $null; $prochain = [datetime]::MinValue; $derniereErreur = ''; $echecs = 0
while ($true) {
    Invoke-Serveur $ecoute $clients $etat $config $PSScriptRoot
    if ([datetime]::Now -ge $prochain) {
        $prochain = [datetime]::Now.AddSeconds(2)
        try {
            if ($null -ne $outlook -and -not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) {
                Write-Journal 'Outlook a été fermé.'
                $outlook = $null; $etat.Outlook = $false
            }
            if ($null -eq $outlook) {
                $outlook = Connect-Outlook $config.calendrier
                if ($null -ne $outlook) {
                    $suivi = New-Suivi $outlook.Dossier (Get-Date)
                    $etat.Outlook = $true; $etat.Calendrier = $outlook.Dossier.FolderPath
                    Write-Journal "Relié à Outlook $($outlook.App.Version), calendrier $($etat.Calendrier), $($suivi.Connus.Count) rdvs à venir."
                } else { $prochain = [datetime]::Now.AddSeconds(5) }
            } else {
                foreach ($n in (Get-Nouveautes $outlook.Dossier $suivi (Get-Date) $config.dureeMaxRdvMinutes)) {
                    Show-Rdvs $etat $n.Titre $n.Rdvs (Get-Date) $config.dureeAffichageSecondes
                    Write-Journal "Nouveau rdv ou rdv déplacé : $($n.Rdvs.Count) date(s), $($etat.Attente.Count) patient(s) en attente."
                }
                if ($etat.Rdvs.Count -or $etat.Attente.Count) { Remove-Annules $etat $outlook.Session $outlook.Dossier }
            }
            $derniereErreur = ''; $echecs = 0; $etat.Outlook = $null -ne $outlook
        } catch {
            # Outlook refuse parfois un appel quand une fenêtre est ouverte : on réessaie au tour suivant.
            $echecs++
            if ($_.Exception.Message -ne $derniereErreur) { $derniereErreur = $_.Exception.Message; Write-Journal "Outlook ne répond pas, nouvel essai : $derniereErreur" }
            if ($echecs -ge 15) { $outlook = $null; $etat.Outlook = $false; $echecs = 0; $prochain = [datetime]::Now.AddSeconds(5) }
        }
    }
    Start-Sleep -Milliseconds 50
}
