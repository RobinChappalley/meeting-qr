# À lancer au cabinet AVANT le programme, Outlook ouvert. Ne modifie rien.
# N'affiche ni titre de rdv ni nom de patient.
. (Join-Path $PSScriptRoot 'fonctions.ps1')
$ErrorActionPreference = 'Stop'
function Ok($t) { Write-Host "[OK]    $t" -ForegroundColor Green }
function Non($t) { Write-Host "[NON]   $t" -ForegroundColor Red }
function Info($t) { Write-Host "        $t" }

Write-Host "`nDiagnostic QR de rendez-vous`n"
Info "Windows $([Environment]::OSVersion.Version), PowerShell $($PSVersionTable.PSVersion)"
$config = Get-Config (Join-Path $PSScriptRoot 'config.json')

if (Get-Process -Name olk -ErrorAction SilentlyContinue) { Non 'Le NOUVEL Outlook est ouvert : ce programme ne peut pas le lire.' }
if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) {
    Non "L'Outlook classique n'est pas ouvert. Ouvre-le, puis relance ce diagnostic."
} else {
    try {
        $o = Connect-Outlook ''
        if ($null -eq $o) { throw 'Outlook est lancé mais aucune fenêtre n''est ouverte.' }
        Ok "Outlook classique, version $($o.App.Version)"
        Write-Host "`nCalendriers trouvés (chemin à copier dans config.json si ce n'est pas celui par défaut) :"
        $defaut = $o.Dossier.EntryID
        function Show-Calendriers($Dossiers) {
            foreach ($d in $Dossiers) {
                try {
                    if ($d.DefaultItemType -eq 1) {
                        $marque = if ($d.EntryID -eq $defaut) { '  <- par défaut' } else { '' }
                        Info "$($d.FolderPath)  ($($d.Items.Count) éléments)$marque"
                    }
                    Show-Calendriers $d.Folders
                } catch { Info "(dossier illisible : $($_.Exception.Message))" }
            }
        }
        Show-Calendriers $o.Session.Folders
        $o = Connect-Outlook $config.calendrier
        Write-Host "`nCalendrier surveillé : $($o.Dossier.FolderPath)"
        $t = Measure-Command { $script:s = New-Suivi $o.Dossier (Get-Date) }
        Ok "$($s.Connus.Count) rdvs à venir lus en $([int]$t.TotalMilliseconds) ms"
        $t = Measure-Command { $script:n = Get-Nouveautes $o.Dossier $s (Get-Date) $config.dureeMaxRdvMinutes }
        if ($t.TotalMilliseconds -lt 500) { Ok "Vérification des nouveautés : $([int]$t.TotalMilliseconds) ms" } else { Non "Vérification lente : $([int]$t.TotalMilliseconds) ms (à me signaler)" }

        Write-Host "`nCrée maintenant un rdv d'essai dans Outlook, dans le futur, et enregistre-le (60 secondes)..."
        $fin = (Get-Date).AddSeconds(60); $vu = $false
        while (-not $vu -and (Get-Date) -lt $fin) {
            Start-Sleep 1
            foreach ($x in (Get-Nouveautes $o.Dossier $s (Get-Date) $config.dureeMaxRdvMinutes)) {
                Ok "Détecté : $('{0:dd.MM.yyyy HH:mm}' -f $x.Rdvs[0].Debut), $($x.Rdvs.Count) date(s)"; $vu = $true
            }
        }
        if (-not $vu) { Non 'Rien détecté. Le rdv est-il dans un autre calendrier de la liste ci-dessus ?' }
    } catch { Non "Erreur Outlook : $($_.Exception.Message)" }
}

Write-Host "`nRéseau"
$a = @(Get-Adresses $config.port)
if ($a.Count) { Ok "Adresse à ouvrir sur l'écran : $($a -join ' ou ')" } else { Non 'Aucune connexion réseau trouvée.' }
try { Get-NetConnectionProfile | ForEach-Object { Info "Réseau « $($_.Name) » : profil $($_.NetworkCategory)" } } catch { }
Read-Host "`nTerminé. Entrée pour fermer"
