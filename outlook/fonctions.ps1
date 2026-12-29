# Fonctions du programme. Compatible Windows PowerShell 5.1 (celui livré avec Windows).
# Confidentialité : le titre Outlook d'un rdv ne sert qu'à regrouper les séances d'un même
# patient, en mémoire. Il n'est ni affiché, ni envoyé à l'écran, ni écrit dans le journal.

function Get-Config([string]$Chemin) {
    $c = [IO.File]::ReadAllText($Chemin, [Text.Encoding]::UTF8) | ConvertFrom-Json
    foreach ($n in 'titre','lieu','fuseau','port','dureeAffichageSecondes','dureeMaxRdvMinutes') {
        if (-not $c.$n) { throw "Réglage manquant dans config.json : $n" }
    }
    $c
}

function Clear-Com($Objet) {
    if ($null -ne $Objet -and [Runtime.InteropServices.Marshal]::IsComObject($Objet)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Objet)
    }
}

# ---------- Lecture du calendrier ----------

function Get-Cle($Item) { '{0:yyyyMMddHHmm}-{1:yyyyMMddHHmm}' -f $Item.Start, $Item.End }

# Mémorise les rdvs déjà présents au démarrage, pour ne réagir qu'aux nouveaux.
function New-Suivi($Dossier, [datetime]$Maintenant) {
    $suivi = @{ Connus = @{}; Demarrage = $Maintenant; Depuis = $Maintenant }
    $items = $Dossier.Items
    $items.Sort('[Start]', $true)
    $i = $items.GetFirst()
    while ($null -ne $i) {
        if ($i.Class -eq 26) {
            if ($i.Start -lt $Maintenant.AddDays(-1)) { Clear-Com $i; break }
            $suivi.Connus[$i.EntryID] = Get-Cle $i
        }
        Clear-Com $i
        $i = $items.GetNext()
    }
    Clear-Com $items
    $suivi
}

# Dates d'une série : les 12 prochaines au maximum, sur 400 jours.
function Get-Occurrences($Item, [datetime]$Maintenant) {
    $liste = @()
    $motif = $Item.GetRecurrencePattern()
    try {
        $jour = $motif.PatternStartDate.Date
        $heure = $motif.StartTime.TimeOfDay
        $limite = $jour.AddDays(400)
        if (-not $motif.NoEndDate -and $motif.PatternEndDate.Date -lt $limite) { $limite = $motif.PatternEndDate.Date }
        while ($jour -le $limite -and $liste.Count -lt 12) {
            $o = $null
            try { $o = $motif.GetOccurrence($jour.Add($heure)) } catch { }   # pas de séance ce jour-là
            if ($null -ne $o) {
                if ($o.Start -gt $Maintenant) { $liste += @{ Id = $Item.EntryID; Debut = $o.Start; Fin = $o.End } }
                Clear-Com $o
            }
            $jour = $jour.AddDays(1)
        }
    } finally { Clear-Com $motif }
    , $liste
}

# Rdvs créés ou déplacés depuis le dernier passage.
# Outlook trie par date de modification : on ne lit que les derniers éléments touchés.
function Get-Nouveautes($Dossier, $Suivi, [datetime]$Maintenant, [int]$DureeMax) {
    $trouves = @()
    $plusRecent = $Suivi.Depuis
    $items = $Dossier.Items
    $items.Sort('[LastModificationTime]', $true)
    $i = $items.GetFirst()
    while ($null -ne $i) {
        $modifie = $i.LastModificationTime
        if ($modifie -lt $Suivi.Depuis) { Clear-Com $i; break }
        if ($modifie -gt $plusRecent) { $plusRecent = $modifie }
        if ($i.Class -eq 26) {
            $id = $i.EntryID; $cle = Get-Cle $i
            $change = $Suivi.Connus[$id] -ne $cle
            $ignore = $i.AllDayEvent -or $i.Sensitivity -ne 0 -or ($i.End - $i.Start).TotalMinutes -gt $DureeMax
            if ($change -and -not $ignore) {
                $rdvs = @()
                if ($i.IsRecurring) {
                    # Série : seulement à sa création (modifier une ancienne série n'affiche rien).
                    if (-not $Suivi.Connus.ContainsKey($id) -and $i.CreationTime -ge $Suivi.Demarrage.AddSeconds(-2)) {
                        $rdvs = Get-Occurrences $i $Maintenant
                    }
                } elseif ($i.Start -gt $Maintenant) {
                    $rdvs = @(@{ Id = $id; Debut = $i.Start; Fin = $i.End })
                }
                if ($rdvs.Count) { $trouves += @{ Titre = ([string]$i.Subject).Trim(); Rdvs = $rdvs } }
            }
            $Suivi.Connus[$id] = $cle
        }
        Clear-Com $i
        $i = $items.GetNext()
    }
    Clear-Com $items
    $Suivi.Depuis = $plusRecent
    [array]::Reverse($trouves)   # du plus ancien au plus récent
    , $trouves
}

# ---------- Ce que montre l'écran ----------

# Un « groupe » = les rdvs d'un même patient (même titre dans Outlook). Un seul groupe est
# à l'écran ; les suivants attendent leur tour dans Attente.
function New-Etat { @{ Version = 1; Groupe = 0; Rdvs = @(); Titre = ''; Fin = [datetime]::MinValue; Attente = @(); Dernier = $null; Outlook = $false; Calendrier = '' } }

function Set-Duree($Etat, [datetime]$Maintenant, [int]$Duree) {
    # Une minute de plus par rdv supplémentaire à scanner.
    $Etat.Fin = $Maintenant.AddSeconds($Duree + 60 * ($Etat.Rdvs.Count - 1))
    $Etat.Dernier = @{ Titre = $Etat.Titre; Rdvs = $Etat.Rdvs }
    $Etat.Version++
}

# Ajoute des rdvs à une liste ; un rdv déplacé remplace son ancienne date.
function Join-Rdvs($Anciens, $Nouveaux) {
    $ids = @($Nouveaux | ForEach-Object { $_.Id })
    , @(@($Anciens | Where-Object { $null -ne $_ -and $ids -notcontains $_.Id }) + @($Nouveaux) | Sort-Object { $_.Debut })
}

function Test-MemePatient($Groupe, [string]$Titre, $Ids) {
    ($Titre -and $Titre -eq $Groupe.Titre) -or @($Groupe.Rdvs | Where-Object { $Ids -contains $_.Id }).Count -gt 0
}

function Hide-Rdvs($Etat) {
    if ($Etat.Rdvs.Count) { $Etat.Version++ }
    $Etat.Rdvs = @(); $Etat.Titre = ''; $Etat.Fin = [datetime]::MinValue
}

# Retire ce qui est expiré, puis fait passer le groupe suivant.
function Update-Ecran($Etat, [datetime]$Maintenant, [int]$Duree) {
    if ($Etat.Rdvs.Count -and $Maintenant -ge $Etat.Fin) { Hide-Rdvs $Etat }
    while (-not $Etat.Rdvs.Count -and $Etat.Attente.Count) {
        $g = $Etat.Attente[0]
        $Etat.Attente = @($Etat.Attente | Select-Object -Skip 1)
        $r = @($g.Rdvs | Where-Object { $_.Debut -gt $Maintenant })
        if ($r.Count) { $Etat.Rdvs = $r; $Etat.Titre = $g.Titre; $Etat.Groupe++; Set-Duree $Etat $Maintenant $Duree }
    }
}

function Show-Rdvs($Etat, [string]$Titre, $Rdvs, [datetime]$Maintenant, [int]$Duree) {
    $Titre = ($Titre -replace '\s+', ' ').Trim()
    $ids = @($Rdvs | ForEach-Object { $_.Id })
    Update-Ecran $Etat $Maintenant $Duree
    if ($Etat.Rdvs.Count -and (Test-MemePatient $Etat $Titre $ids)) {
        $Etat.Rdvs = Join-Rdvs $Etat.Rdvs $Rdvs
        Set-Duree $Etat $Maintenant $Duree
        return
    }
    foreach ($g in $Etat.Attente) {
        if (Test-MemePatient $g $Titre $ids) { $g.Rdvs = Join-Rdvs $g.Rdvs $Rdvs; return }
    }
    $Etat.Attente = @($Etat.Attente) + @(@{ Titre = $Titre; Rdvs = @($Rdvs) })
    Update-Ecran $Etat $Maintenant $Duree
}

function Restore-Rdvs($Etat, [datetime]$Maintenant, [int]$Duree) {
    if ($null -eq $Etat.Dernier) { return }
    if ($Etat.Rdvs.Count) { return }
    $r = @($Etat.Dernier.Rdvs | Where-Object { $_.Debut -gt $Maintenant })
    if (-not $r.Count) { return }
    $Etat.Rdvs = $r; $Etat.Titre = $Etat.Dernier.Titre; $Etat.Groupe++
    Set-Duree $Etat $Maintenant $Duree
}

# Le rdv a-t-il été supprimé dans Outlook, ou passé en « Privé » ?
function Test-Annule([string]$Id, $Session, [string]$IdDossier) {
    if ($Id -eq 'essai') { return $false }
    $i = $null; $parent = $null
    try {
        $i = $Session.GetItemFromID($Id)
        $parent = $i.Parent
        return ($i.Sensitivity -ne 0 -or $parent.EntryID -ne $IdDossier)
    } catch {
        $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
        if ($e.HResult -ne -2147221233) { throw }   # 0x8004010F : introuvable, donc supprimé
        return $true
    } finally { Clear-Com $parent; Clear-Com $i }
}

# Retire ces rdvs de l'écran et de la file d'attente.
function Remove-Annules($Etat, $Session, $Dossier) {
    $idDossier = $Dossier.EntryID
    $groupes = @($Etat) + @($Etat.Attente)
    $ids = @($groupes | ForEach-Object { $_.Rdvs } | Where-Object { $null -ne $_ } | ForEach-Object { $_.Id } | Select-Object -Unique)
    $annules = @($ids | Where-Object { Test-Annule $_ $Session $idDossier })
    if (-not $annules.Count) { return }
    foreach ($g in $groupes) { $g.Rdvs = @($g.Rdvs | Where-Object { $annules -notcontains $_.Id }) }
    $Etat.Attente = @($Etat.Attente | Where-Object { $_.Rdvs.Count })
    $Etat.Dernier = if ($Etat.Rdvs.Count) { @{ Titre = $Etat.Titre; Rdvs = $Etat.Rdvs } } else { $null }
    $Etat.Version++
}

function ConvertTo-EtatJson($Etat, $Config, [datetime]$Maintenant) {
    Update-Ecran $Etat $Maintenant $Config.dureeAffichageSecondes
    $rdvs = @($Etat.Rdvs | ForEach-Object { [ordered]@{ debut = '{0:yyyyMMddHHmm}' -f $_.Debut; fin = '{0:yyyyMMddHHmm}' -f $_.Fin } })
    [ordered]@{ version = $Etat.Version; groupe = $Etat.Groupe; titre = $Config.titre; lieu = $Config.lieu; fuseau = $Config.fuseau; rdvs = $rdvs } |
        ConvertTo-Json -Depth 4 -Compress
}

# ---------- Petit serveur web local ----------

function New-Reponse([int]$Code, [string]$Type, [byte[]]$Corps) {
    $texte = @{ 200 = 'OK'; 403 = 'Forbidden'; 404 = 'Not Found' }[$Code]
    $tete = "HTTP/1.1 $Code $texte`r`nContent-Type: $Type; charset=utf-8`r`nContent-Length: $($Corps.Length)`r`n" +
        "Cache-Control: no-store`r`nX-Content-Type-Options: nosniff`r`nX-Frame-Options: DENY`r`nConnection: close`r`n`r`n"
    , ([Text.Encoding]::ASCII.GetBytes($tete) + $Corps)
}

function Get-Reponse([string]$Requete, [bool]$DepuisCePc, $Etat, $Config, [string]$Racine, [datetime]$Maintenant) {
    $utf8 = [Text.Encoding]::UTF8
    $ligne = ($Requete -split "`r`n")[0] -split ' '
    $route = "$($ligne[0]) $(($ligne[1] -split '\?')[0])"
    # Les actions exigent cet en-tête : une page web quelconque ne peut pas l'envoyer à notre place.
    $action = $Requete -match '(?im)^X-Rdv: 1\s*$'
    $duree = [int]$Config.dureeAffichageSecondes
    $page = { param($f, $t) New-Reponse 200 $t ([IO.File]::ReadAllBytes((Join-Path $Racine $f))) }
    $ok = { New-Reponse 200 'application/json' $utf8.GetBytes('{"ok":true}') }

    if ($route -eq 'GET /') { return , (& $page 'ecran.html' 'text/html') }
    if ($route -eq 'GET /qrcode.js') { return , (& $page 'qrcode.js' 'application/javascript') }
    if ($route -eq 'GET /etat') { return , (New-Reponse 200 'application/json' $utf8.GetBytes((ConvertTo-EtatJson $Etat $Config $Maintenant))) }
    if ($route -eq 'POST /masquer' -and $action) { Hide-Rdvs $Etat; return , (& $ok) }

    # Le reste est réservé au PC du cabinet.
    if ($DepuisCePc) {
        if ($route -eq 'GET /controle') { return , (& $page 'controle.html' 'text/html') }
        if ($route -eq 'GET /infos') {
            Update-Ecran $Etat $Maintenant $duree
            $reste = if ($Etat.Rdvs.Count -and $Etat.Fin -gt $Maintenant) { [int]($Etat.Fin - $Maintenant).TotalSeconds } else { 0 }
            $j = [ordered]@{ outlook = $Etat.Outlook; calendrier = $Etat.Calendrier; affiches = $Etat.Rdvs.Count
                secondes = $reste; attente = $Etat.Attente.Count; rappel = ($null -ne $Etat.Dernier -and -not $Etat.Rdvs.Count); adresses = @(Get-Adresses $Config.port) }
            return , (New-Reponse 200 'application/json' $utf8.GetBytes(($j | ConvertTo-Json -Compress)))
        }
        if ($route -eq 'POST /reafficher' -and $action) { Restore-Rdvs $Etat $Maintenant $duree; return , (& $ok) }
        if ($route -eq 'POST /essai' -and $action) {
            $d = $Maintenant.Date.AddDays(14).AddHours(14.5)
            Show-Rdvs $Etat '' @(@{ Id = 'essai'; Debut = $d; Fin = $d.AddMinutes(45) }) $Maintenant $duree
            return , (& $ok)
        }
    } elseif ($route -match ' /(controle|infos|reafficher|essai)$') { return , (New-Reponse 403 'text/plain' $utf8.GetBytes('Réservé au PC du cabinet.')) }
    , (New-Reponse 404 'text/plain' $utf8.GetBytes('Introuvable'))
}

function Get-Adresses([int]$Port) {
    $ips = [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces() |
        Where-Object { $_.OperationalStatus -eq 'Up' -and $_.NetworkInterfaceType -ne 'Loopback' } |
        Where-Object { @($_.GetIPProperties().GatewayAddresses).Count } |
        ForEach-Object { $_.GetIPProperties().UnicastAddresses } |
        Where-Object { $_.Address.AddressFamily -eq 'InterNetwork' } | ForEach-Object { $_.Address.ToString() }
    @($ips | Where-Object { $_ -notlike '169.254.*' } | ForEach-Object { "http://${_}:$Port/" })
}

# Répond aux requêtes en attente sans jamais bloquer : les navigateurs ouvrent
# parfois des connexions d'avance sans rien envoyer.
function Invoke-Serveur($Ecoute, $Clients, $Etat, $Config, [string]$Racine) {
    while ($Ecoute.Pending()) {
        $c = $Ecoute.AcceptTcpClient(); $c.SendTimeout = 1000
        [void]$Clients.Add(@{ Tcp = $c; Texte = ''; Depuis = [datetime]::Now })
    }
    foreach ($c in @($Clients)) {
        $fermer = $false
        try {
            $n = $c.Tcp.Available
            if ($n -gt 0) {
                $tampon = New-Object byte[] ([math]::Min($n, 8192))
                $lu = $c.Tcp.GetStream().Read($tampon, 0, $tampon.Length)
                $c.Texte += [Text.Encoding]::ASCII.GetString($tampon, 0, $lu)
                if ($c.Texte.Contains("`r`n`r`n")) {
                    $distant = $c.Tcp.Client.RemoteEndPoint.Address
                    if ($distant.IsIPv4MappedToIPv6) { $distant = $distant.MapToIPv4() }
                    $r = Get-Reponse $c.Texte ([Net.IPAddress]::IsLoopback($distant)) $Etat $Config $Racine ([datetime]::Now)
                    $c.Tcp.GetStream().Write($r, 0, $r.Length)
                    $fermer = $true
                }
            }
            if ($c.Texte.Length -gt 16384 -or ([datetime]::Now - $c.Depuis).TotalSeconds -gt 5) { $fermer = $true }
        } catch { $fermer = $true }
        if ($fermer) { $c.Tcp.Close(); $Clients.Remove($c) }
    }
}

# ---------- Connexion à Outlook ----------

# Se rattache à l'Outlook déjà ouvert. Ne le démarre jamais lui-même.
function Connect-Outlook([string]$Chemin) {
    if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) { return $null }
    $app = New-Object -ComObject Outlook.Application
    if ($app.Explorers.Count -eq 0) { Clear-Com $app; return $null }   # pas encore ouvert, ou en train de se fermer
    $session = $app.Session
    if ($Chemin) {
        $dossier = $session
        foreach ($nom in $Chemin.Trim('\').Split('\')) { $dossier = $dossier.Folders.Item($nom) }
    } else { $dossier = $session.GetDefaultFolder(9) }
    if ($dossier.DefaultItemType -ne 1) { throw "Ce dossier n'est pas un calendrier : $($dossier.FolderPath)" }
    @{ App = $app; Session = $session; Dossier = $dossier }
}
