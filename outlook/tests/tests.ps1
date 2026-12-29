# Tests avec un faux calendrier Outlook. Lancer : powershell -File tests\tests.ps1
. (Join-Path $PSScriptRoot '..' | Join-Path -ChildPath 'fonctions.ps1')
$ErrorActionPreference = 'Stop'
$script:rates = 0; $script:total = 0
function Verifier($Nom, $Obtenu, $Attendu) {
    $script:total++
    if ("$Obtenu" -ceq "$Attendu") { Write-Host "ok    $Nom" } else { $script:rates++; Write-Host "RATÉ  $Nom : obtenu '$Obtenu', attendu '$Attendu'" }
}
$t0 = [datetime]'2027-01-05 10:00:00'
$script:n = 0
function Rdv($Debut, $Titre = 'Patient A', $Modifie = $t0, $Minutes = 45) {
    $script:n++
    [pscustomobject]@{ EntryID = "id$script:n"; Class = 26; Subject = $Titre; Start = [datetime]$Debut; End = ([datetime]$Debut).AddMinutes($Minutes)
        AllDayEvent = $false; Sensitivity = 0; IsRecurring = $false; CreationTime = $Modifie; LastModificationTime = $Modifie; Parent = [pscustomobject]@{ EntryID = 'cal' } }
}
function Calendrier($Liste) {
    $l = New-Object Collections.ArrayList; foreach ($x in $Liste) { [void]$l.Add($x) }
    $d = [pscustomobject]@{ EntryID = 'cal'; Liste = $l }
    $d | Add-Member ScriptProperty Items {
        $o = [pscustomobject]@{ L = @($this.Liste); P = 0 }
        $o | Add-Member ScriptMethod Sort { param($c, $desc) $c = $c.Trim('[', ']'); $this.L = @($this.L | Sort-Object $c -Descending:$desc) }
        $o | Add-Member ScriptMethod GetFirst { $this.P = 0; if ($this.L.Count) { $this.L[0] } else { $null } }
        $o | Add-Member ScriptMethod GetNext { $this.P++; if ($this.P -lt $this.L.Count) { $this.L[$this.P] } else { $null } }
        $o
    }
    $d
}
function Nouv($c, $s, $quand) { , (Get-Nouveautes $c $s $quand 180) }

$ancien = Rdv '2027-01-12 09:00' 'Patient Z' $t0.AddDays(-3)
$c = Calendrier @($ancien, (Rdv '2026-05-01 09:00' 'Vieux' $t0.AddDays(-200)))
$s = New-Suivi $c $t0
Verifier 'le démarrage mémorise les rdvs à venir' $s.Connus.Count 1
Verifier 'rien de neuf au départ' (Nouv $c $s $t0).Count 0

$a = Rdv '2027-01-12 14:30' 'Patient A' $t0.AddSeconds(10); [void]$c.Liste.Add($a)
$r = Nouv $c $s $t0.AddSeconds(11)
Verifier 'un nouveau rdv est détecté' $r.Count 1
Verifier 'à la bonne heure' ('{0:yyyyMMddHHmm}' -f $r[0].Rdvs[0].Debut) '202701121430'
Verifier 'une seule fois' (Nouv $c $s $t0.AddSeconds(13)).Count 0
$b = Rdv '2027-01-19 14:30' 'Patient A' $t0.AddSeconds(10); [void]$c.Liste.Add($b)
Verifier 'un second rdv enregistré dans la même seconde n''est pas perdu' (Nouv $c $s $t0.AddSeconds(14)).Count 1

$a.LastModificationTime = $t0.AddSeconds(20); $a.Subject = 'Patient A (note)'
Verifier 'modifier le titre ne réaffiche rien' (Nouv $c $s $t0.AddSeconds(21)).Count 0
$ancien.Start = [datetime]'2027-01-13 09:00'; $ancien.End = $ancien.Start.AddMinutes(45); $ancien.LastModificationTime = $t0.AddSeconds(30)
Verifier 'déplacer un ancien rdv l''affiche' (Nouv $c $s $t0.AddSeconds(31)).Count 1

$p = Rdv '2027-01-14 12:00' 'Dentiste' $t0.AddSeconds(40); $p.Sensitivity = 2
$j = Rdv '2027-01-15 00:00' 'Congé' $t0.AddSeconds(40) 1440; $j.AllDayEvent = $true
$l = Rdv '2027-01-16 08:00' 'Formation' $t0.AddSeconds(40) 480
$v = Rdv '2027-01-02 08:00' 'Passé' $t0.AddSeconds(40)
$m = Rdv '2027-01-16 08:00' 'Autre type' $t0.AddSeconds(40); $m.Class = 53
foreach ($x in $p, $j, $l, $v, $m) { [void]$c.Liste.Add($x) }
Verifier 'privé, journée entière, trop long, passé et non-rdv sont ignorés' (Nouv $c $s $t0.AddSeconds(41)).Count 0

$serie = Rdv '2027-01-20 10:00' 'Patient S' $t0.AddSeconds(50); $serie.IsRecurring = $true
$serie | Add-Member ScriptMethod GetRecurrencePattern {
    $m = [pscustomobject]@{ PatternStartDate = [datetime]'2027-01-20'; PatternEndDate = [datetime]'2027-03-17'; NoEndDate = $false; StartTime = [datetime]'1899-12-30 10:00' }
    $m | Add-Member ScriptMethod GetOccurrence { param($d) if ((($d.Date - $this.PatternStartDate).Days % 7) -ne 0) { throw 'absent' }; [pscustomobject]@{ Start = $d; End = $d.AddMinutes(45) } }
    $m
}
[void]$c.Liste.Add($serie)
$r = Nouv $c $s $t0.AddSeconds(51)
Verifier 'une série de 9 semaines donne 9 dates' $r[0].Rdvs.Count 9
$serie.LastModificationTime = $t0.AddSeconds(55); $serie.End = $serie.End.AddMinutes(15)
Verifier 'modifier une série n''affiche rien' (Nouv $c $s $t0.AddSeconds(56)).Count 0

# Écran
$cfg = [pscustomobject]@{ titre = 'Physiothérapie'; lieu = 'Rue 1, Lausanne'; fuseau = 'Europe/Zurich'; port = 8765; dureeAffichageSecondes = 120; dureeMaxRdvMinutes = 180 }
$e = New-Etat
function D($id, $q) { @{ Id = $id; Debut = [datetime]$q; Fin = ([datetime]$q).AddMinutes(45) } }
Show-Rdvs $e 'Mme Secret' @(D 'x' '2027-02-02 10:00') $t0 120
Show-Rdvs $e 'Mme Secret' @(D 'y' '2027-01-26 10:00') $t0.AddSeconds(30) 120
Verifier 'même titre : regroupés' $e.Rdvs.Count 2
Verifier 'dans l''ordre des dates' $e.Rdvs[0].Id 'y'
$json = ConvertTo-EtatJson $e $cfg $t0.AddSeconds(31)
Verifier 'le nom du patient n''est jamais envoyé' ($json -match 'Secret') 'False'
Verifier 'toujours visible à 2 min 50 avec deux rdvs' (($json = ConvertTo-EtatJson $e $cfg $t0.AddSeconds(200)) -match '202701261000') 'True'
Verifier 'masqué ensuite' ((ConvertTo-EtatJson $e $cfg $t0.AddSeconds(211) | ConvertFrom-Json).rdvs.Count) 0
Restore-Rdvs $e $t0.AddSeconds(300) 120
Verifier 'réafficher ramène les deux' $e.Rdvs.Count 2
Show-Rdvs $e 'M. Autre' @(D 'z' '2027-01-27 10:00') $t0.AddSeconds(310) 120
Verifier 'autre patient : le premier reste à l''écran' (($e.Rdvs | ForEach-Object { $_.Id }) -join ',') 'y,x'
Verifier 'le suivant attend' $e.Attente.Count 1
Show-Rdvs $e 'm.  autre ' @(D 'z2' '2027-02-03 10:00') $t0.AddSeconds(312) 120
Verifier 'le patient en attente est regroupé aussi, malgré casse et espaces' "$($e.Attente.Count)/$($e.Attente[0].Rdvs.Count)" '1/2'
Show-Rdvs $e 'mme secret' @(D 'w' '2027-02-09 10:00') $t0.AddSeconds(313) 120
Verifier 'le patient affiché peut encore recevoir un rdv' $e.Rdvs.Count 3
$g = $e.Groupe; Hide-Rdvs $e; Update-Ecran $e $t0.AddSeconds(315) 120
Verifier 'terminé : le suivant passe' (($e.Rdvs | ForEach-Object { $_.Id }) -join ',') 'z,z2'
Verifier 'c''est un nouveau groupe' ($e.Groupe - $g) 1
Verifier 'avec son temps complet' ($e.Fin - $t0).TotalSeconds 495
$e.Rdvs = @($e.Rdvs[0])
Show-Rdvs $e 'M. Autre' @(D 'z' '2027-01-28 11:00') $t0.AddSeconds(320) 120
Verifier 'rdv corrigé : une seule date, la nouvelle' (($e.Rdvs | ForEach-Object { '{0:ddHH}' -f $_.Debut }) -join ',') '2811'
Verifier 'un seul rdv reste une liste en JSON' ((ConvertTo-EtatJson $e $cfg $t0.AddSeconds(321)) -match '"rdvs":\[\{') 'True'
Hide-Rdvs $e; Show-Rdvs $e '' @(D 'v1' '2027-01-28 11:00') $t0.AddSeconds(330) 120
Show-Rdvs $e '' @(D 'v2' '2027-01-29 11:00') $t0.AddSeconds(331) 120
Verifier 'sans titre : jamais regroupés' "$($e.Rdvs.Count)/$($e.Attente.Count)" '1/1'
[void](ConvertTo-EtatJson $e $cfg $t0.AddSeconds(451))
Verifier 'temps écoulé : le suivant passe' $e.Rdvs[0].Id 'v2'

$session = [pscustomobject]@{ R = $null }
$session | Add-Member ScriptMethod GetItemFromID { param($id) $this.R }
$session.R = [pscustomobject]@{ Sensitivity = 0; Parent = [pscustomobject]@{ EntryID = 'cal' } }
Remove-Annules $e $session $c; Verifier 'rdv toujours là : reste affiché' $e.Rdvs.Count 1
$session.R = [pscustomobject]@{ Sensitivity = 0; Parent = [pscustomobject]@{ EntryID = 'corbeille' } }
Remove-Annules $e $session $c; Verifier 'rdv supprimé : retiré de l''écran' $e.Rdvs.Count 0
$e.Attente = @(@{ Titre = 'Q'; Rdvs = @(D 'q' '2027-02-09 10:00') }); Remove-Annules $e $session $c; Verifier 'et de la file d''attente' $e.Attente.Count 0
Verifier 'et impossible à réafficher' ($null -eq $e.Dernier) 'True'

function Code($req, $local) { ([Text.Encoding]::UTF8.GetString((Get-Reponse $req $local $e $cfg (Join-Path $PSScriptRoot '..') $t0)) -split ' ')[1] }
Verifier 'écran accessible du réseau' (Code "GET / HTTP/1.1`r`n`r`n" $false) 200
Verifier 'contrôle refusé hors du PC' (Code "GET /controle HTTP/1.1`r`n`r`n" $false) 403
Verifier 'contrôle permis sur le PC' (Code "GET /controle HTTP/1.1`r`n`r`n" $true) 200
Hide-Rdvs $e
Verifier 'infos lisibles quand rien n''est affiché' (Code "GET /infos HTTP/1.1`r`n`r`n" $true) 200
Verifier 'autres fichiers inaccessibles' (Code "GET /../config.json HTTP/1.1`r`n`r`n" $true) 404
Verifier 'action sans en-tête refusée' (Code "POST /masquer HTTP/1.1`r`n`r`n" $true) 404
Verifier 'action avec en-tête acceptée' (Code "POST /masquer HTTP/1.1`r`nX-Rdv: 1`r`n`r`n" $false) 200

Write-Host "`n$($script:total - $script:rates) / $script:total tests réussis"
if ($script:rates) { exit 1 }
