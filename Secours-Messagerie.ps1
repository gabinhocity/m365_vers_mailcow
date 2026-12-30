<#
.SYNOPSIS
  Copie les adresses de Microsoft 365 vers une messagerie de secours mailcow.
.DESCRIPTION
  Microsoft 365 est seulement lu. Le script crée dans mailcow les boîtes, les alias,
  les boîtes partagées et les listes de distribution. Il ne supprime jamais rien.
  Les boîtes reçoivent le courrier mais restent fermées à la connexion jusqu'à « Activer ».
.PARAMETER Action
  Lire           Lit Microsoft 365 et enregistre le résultat, sans toucher à mailcow.
  Cle            Enregistre la clé d'API de mailcow, chiffrée pour votre compte Windows.
  Synchroniser   Lit Microsoft 365 et crée ce qui manque dans mailcow.
  Activer        Ouvre les boîtes et produit la feuille des mots de passe. Microsoft n'est pas contacté.
                 Les personnes parties ou bloquées dans Microsoft 365 restent fermées, sauf avec -Boites.
  Desactiver     Referme les boîtes après l'incident.
.PARAMETER Simulation
  Affiche ce qui serait fait, sans rien modifier.
.PARAMETER Fichier
  Synchronise depuis une lecture déjà enregistrée, sans se connecter à Microsoft 365.
.EXAMPLE
  .\Secours-Messagerie.ps1 Synchroniser -Simulation
.LINK
  https://www.gabinhocity.eu/
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0)][ValidateSet('Lire', 'Cle', 'Synchroniser', 'Activer', 'Desactiver')][string]$Action,
    [string]$Reglages = (Join-Path $PSScriptRoot 'reglages.psd1'),
    [string]$Fichier,
    [string[]]$Boites,
    [switch]$Simulation
)
$ErrorActionPreference = 'Stop'
$Version = '0.2'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$R = Import-PowerShellDataFile -LiteralPath $Reglages
$Domaines = @($R.Domaines | ForEach-Object { "$_".Trim().ToLower() } | Where-Object { $_ })
if (-not $Domaines -or -not $R.Serveur) { throw 'Indiquez Serveur et Domaines dans reglages.psd1.' }
$Serveur = $R.Serveur.TrimEnd('/')
$Quota = if ($R.QuotaMo) { [int]$R.QuotaMo } else { 2048 }
$Dossier = Split-Path -Parent (Resolve-Path -LiteralPath $Reglages)
$FichierCle = Join-Path $Dossier 'cle-api.dat'
$FichierLecture = Join-Path $Dossier 'derniere-lecture.json'
$script:Compte = @{ cree = 0; modifie = 0; inchange = 0; erreur = 0 }

function Dire([string]$Texte, [string]$Couleur = 'Gray') {
    Write-Host $Texte -ForegroundColor $Couleur
    if ($Action -ne 'Cle') { "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $Texte" | Add-Content -LiteralPath (Join-Path $Dossier 'journal.txt') -Encoding UTF8 }
}

# ---------- mailcow ----------
function Appel-Mailcow([string]$Methode, [string]$Chemin, $Corps) {
    $p = @{ Method = $Methode; Uri = "$Serveur/api/v1/$Chemin"; Headers = @{ 'X-API-Key' = $script:Cle }; UseBasicParsing = $true; TimeoutSec = 60 }
    if ($Corps) { $p.Body = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $Corps -Depth 8 -Compress)); $p.ContentType = 'application/json; charset=utf-8' }
    $w = Invoke-WebRequest @p
    $t = [Text.Encoding]::UTF8.GetString($w.RawContentStream.ToArray())
    if (-not $t) { return }
    $o = ConvertFrom-Json -InputObject $t
    # mailcow répond 200 même en cas d'échec : le résultat est dans « type »
    foreach ($m in @($o)) { if ($m.type -in 'error', 'danger') { throw "mailcow : $(@($m.msg) -join ' ')" } }
    $o
}
function Lire-Mailcow([string]$Chemin) {
    # une liste vide revient sous la forme {} : on ne garde que les vrais objets
    @(Appel-Mailcow GET $Chemin | ForEach-Object { $_ } | Where-Object { $_ -and @($_.PSObject.Properties).Count })
}
function Faire([string]$Genre, [string]$Quoi, [string]$Chemin, $Corps) {
    $signe = if ($Genre -eq 'cree') { '+' } else { '~' }
    if ($Simulation) { Dire "  $signe $Quoi (simulation)" Cyan; $script:Compte[$Genre]++; return $true }
    try { $null = Appel-Mailcow POST $Chemin $Corps; Dire "  $signe $Quoi" Green; $script:Compte[$Genre]++; return $true }
    catch { Dire "  ! $Quoi : $($_.Exception.Message)" Red; $script:Compte.erreur++; return $false }
}
function Meme($A, $B) {
    $a1 = @(@($A) | Where-Object { $_ } | ForEach-Object { "$_".ToLower() } | Sort-Object -Unique) -join ','
    $b1 = @(@($B) | Where-Object { $_ } | ForEach-Object { "$_".ToLower() } | Sort-Object -Unique) -join ','
    $a1 -eq $b1
}
function Domaine-De([string]$Adresse) { ($Adresse -split '@')[-1].ToLower() }
function Nouveau-MotDePasse {
    # 4 groupes de 4, sans les caractères qui se confondent une fois imprimés
    $c = 'abcdefghjkmnpqrstuvwxyz'; $M = 'ABCDEFGHJKLMNPQRSTUVWXYZ'; $n = '23456789'
    $tout = $c + $M + $n
    $g = [Security.Cryptography.RandomNumberGenerator]::Create()
    $tire = { param($s) $o = New-Object byte[] 1; do { $g.GetBytes($o) } while ($o[0] -ge 256 - (256 % $s.Length)); $s[$o[0] % $s.Length] }
    do { $mdp = (1..4 | ForEach-Object { -join (1..4 | ForEach-Object { & $tire $tout }) }) -join '-' }
    until ($mdp -cmatch '[a-z]' -and $mdp -cmatch '[A-Z]' -and $mdp -match '\d')
    $g.Dispose(); $mdp
}

# ---------- lecture de Microsoft 365 ----------
function Lire-Microsoft365 {
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) { throw 'Il manque le module Exchange : Install-Module ExchangeOnlineManagement -Scope CurrentUser' }
    Import-Module ExchangeOnlineManagement
    $p = @{ ShowBanner = $false; CommandName = 'Get-AcceptedDomain', 'Get-Mailbox', 'Get-MailboxPermission', 'Get-Recipient', 'Get-DistributionGroup', 'Get-DistributionGroupMember', 'Get-DynamicDistributionGroup', 'Get-DynamicDistributionGroupMember', 'Get-UnifiedGroup', 'Get-UnifiedGroupLinks' }
    if ($R.Application) { $p.AppId = $R.Application; $p.CertificateThumbprint = $R.Certificat; $p.Organization = $R.Organisation }
    elseif ((Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')) { $p.DisableWAM = $true }
    Connect-ExchangeOnline @p
    try {
        $acceptes = @((Get-AcceptedDomain).DomainName | ForEach-Object { "$_".ToLower() })
        $absents = @($Domaines | Where-Object { $acceptes -notcontains $_ })
        if ($absents) { throw "Ce domaine n'appartient pas à cette organisation Microsoft 365 : $($absents -join ', ')" }

        $adresses = { param($o) @($o.EmailAddresses | ForEach-Object { "$_" } | Where-Object { $_ -match '^smtp:' } | ForEach-Object { ($_ -replace '^smtp:', '').ToLower() }) }
        $brut = @(Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox, SharedMailbox)
        $parUpn = @{}
        foreach ($b in $brut) { $parUpn["$($b.UserPrincipalName)".ToLower()] = "$($b.PrimarySmtpAddress)".ToLower() }
        $liste = foreach ($b in $brut) {
            $partagee = "$($b.RecipientTypeDetails)" -eq 'SharedMailbox'
            $acces = @()
            if ($partagee) {
                $acces = @(Get-MailboxPermission -Identity "$($b.ExchangeGuid)" | Where-Object { $_.AccessRights -match 'FullAccess' -and -not $_.IsInherited -and -not $_.Deny } |
                    ForEach-Object { $parUpn["$($_.User)".ToLower()] } | Where-Object { $_ })
            }
            [pscustomobject]@{ adresse = "$($b.PrimarySmtpAddress)".ToLower(); nom = "$($b.DisplayName)"; partagee = $partagee; bloquee = (-not $partagee -and [bool]$b.AccountDisabled); alias = @(& $adresses $b); acces = $acces }
        }
        $membres = { param($m) @($m | ForEach-Object { "$($_.PrimarySmtpAddress)".ToLower() } | Where-Object { $_ -match '@' }) }
        $groupes = @(
            foreach ($g in @(Get-DistributionGroup -ResultSize Unlimited)) {
                [pscustomobject]@{ adresse = "$($g.PrimarySmtpAddress)".ToLower(); nom = "$($g.DisplayName)"; alias = @(& $adresses $g); interne = [bool]$g.RequireSenderAuthenticationEnabled; membres = @(& $membres (Get-DistributionGroupMember -Identity "$($g.Guid)" -ResultSize Unlimited)) }
            }
            foreach ($g in @(Get-DynamicDistributionGroup -ResultSize Unlimited)) {
                [pscustomobject]@{ adresse = "$($g.PrimarySmtpAddress)".ToLower(); nom = "$($g.DisplayName)"; alias = @(& $adresses $g); interne = [bool]$g.RequireSenderAuthenticationEnabled; membres = @(& $membres (Get-DynamicDistributionGroupMember -Identity "$($g.Guid)" -ResultSize Unlimited)) }
            }
            foreach ($g in @(Get-UnifiedGroup -ResultSize Unlimited)) {
                [pscustomobject]@{ adresse = "$($g.PrimarySmtpAddress)".ToLower(); nom = "$($g.DisplayName)"; alias = @(& $adresses $g); interne = [bool]$g.RequireSenderAuthenticationEnabled; membres = @(& $membres (Get-UnifiedGroupLinks -Identity "$($g.Guid)" -LinkType Members -ResultSize Unlimited)) }
            }
        )
        [pscustomobject]@{ date = (Get-Date -Format s); domaines = $Domaines; boites = @($liste); listes = @($groupes) }
    } finally { Disconnect-ExchangeOnline -Confirm:$false }
}

# ---------- actions ----------
if ($Action -eq 'Cle') {
    $s = Read-Host "Clé d'API de $Serveur" -AsSecureString
    $s | ConvertFrom-SecureString | Set-Content -LiteralPath $FichierCle
    Write-Host "Clé enregistrée. Seul votre compte Windows, sur ce poste, peut la relire."
    return
}
if ($Action -eq 'Lire') {
    $src = Lire-Microsoft365
    ConvertTo-Json -InputObject $src -Depth 6 | Set-Content -LiteralPath $FichierLecture -Encoding UTF8
    foreach ($b in $src.boites) { Dire "  $($b.adresse)$(if ($b.partagee) { " (partagée, $(@($b.acces).Count) accès)" })$(if ($b.bloquee) { ' (connexion bloquée)' }), $(@($b.alias | Where-Object { $_ -ne $b.adresse }).Count) alias" }
    foreach ($l in $src.listes) { Dire "  liste $($l.adresse), $(@($l.membres).Count) membre(s)" }
    Dire "Lu : $(@($src.boites).Count) boîte(s) et $(@($src.listes).Count) liste(s), enregistrées dans $FichierLecture" White
    return
}
if (-not (Test-Path -LiteralPath $FichierCle)) { throw 'Enregistrez d''abord la clé : .\Secours-Messagerie.ps1 Cle' }
$script:Cle = (New-Object Net.NetworkCredential('', (Get-Content -LiteralPath $FichierCle | ConvertTo-SecureString))).Password
Dire "Secours-Messagerie $Version, action $Action$(if ($Simulation) { ' (simulation)' })" White

$enPlace = @{}
foreach ($b in (Lire-Mailcow 'get/mailbox/all')) { if ($Domaines -contains $b.domain) { $enPlace[$b.username.ToLower()] = $b } }

if ($Action -in 'Activer', 'Desactiver') {
    # les boîtes partagées n'ont pas de connexion propre, elles s'ouvrent depuis celle de leurs membres
    $cibles = @($enPlace.Values | Where-Object { -not [int]$_.attributes.shared -and (-not $Boites -or $Boites -contains $_.username) } | Sort-Object username)
    if ($Action -eq 'Activer' -and -not $Boites) {
        if (Test-Path -LiteralPath $FichierLecture) {
            $lu = Get-Content -LiteralPath $FichierLecture -Raw -Encoding UTF8 | ConvertFrom-Json
            $ouvrables = @($lu.boites | Where-Object { -not $_.bloquee } | ForEach-Object { $_.adresse })
            $ecartees = @($cibles | Where-Object { $ouvrables -notcontains $_.username })
            $cibles = @($cibles | Where-Object { $ouvrables -contains $_.username })
            Dire "Dernière lecture de Microsoft 365 : $($lu.date)"
            if ($ecartees) { Dire "Laissées fermées, car parties ou bloquées dans Microsoft 365 : $($ecartees.username -join ', '). Pour les ouvrir quand même : -Boites adresse" Yellow }
        } else { Dire 'Aucune lecture enregistrée : toutes les boîtes de mailcow sont ouvertes.' Yellow }
    }
    if ($Action -eq 'Activer' -and -not $Boites) {
        # ne pas changer un mot de passe déjà distribué
        $deja = @($cibles | Where-Object { [int]$_.active -eq 1 })
        $cibles = @($cibles | Where-Object { [int]$_.active -ne 1 })
        if ($deja) { Dire "Déjà ouvertes, mot de passe inchangé : $($deja.username -join ', ')"; $script:Compte.inchange += $deja.Count }
    }
    $inconnues = @($Boites | Where-Object { $_ -and -not $enPlace.ContainsKey($_.ToLower()) })
    if ($inconnues) { Dire "  ! Boîtes absentes de mailcow : $($inconnues -join ', ')" Red; $script:Compte.erreur += $inconnues.Count }
    if ($Action -eq 'Desactiver') {
        foreach ($b in $cibles) { $null = Faire modifie "$($b.username) fermée à la connexion" 'edit/mailbox' @{ items = @($b.username); attr = @{ active = 2 } } }
    } else {
        $feuille = foreach ($b in $cibles) {
            $mdp = Nouveau-MotDePasse
            if (Faire modifie "$($b.username) ouverte" 'edit/mailbox' @{ items = @($b.username); attr = @{ active = 1; password = $mdp; password2 = $mdp } }) {
                [pscustomobject]@{ Nom = $b.name; Adresse = $b.username; 'Mot de passe' = $mdp; Webmail = $Serveur }
            }
        }
        if ($feuille -and -not $Simulation) {
            $csv = Join-Path $Dossier "mots-de-passe-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
            $feuille | Export-Csv -LiteralPath $csv -NoTypeInformation -Delimiter ';' -Encoding UTF8
            Dire "Feuille des mots de passe : $csv" Yellow
            Dire 'Imprimez-la, distribuez-la en main propre, puis supprimez le fichier.' Yellow
        }
    }
}

if ($Action -eq 'Synchroniser') {
    $src = if ($Fichier) { Get-Content -LiteralPath $Fichier -Raw -Encoding UTF8 | ConvertFrom-Json } else { Lire-Microsoft365 }
    $garde = { param($a) $a -and $Domaines -contains (Domaine-De $a) }
    $voulues = @($src.boites | Where-Object { & $garde $_.adresse })
    $listes = @($src.listes | Where-Object { & $garde $_.adresse })
    if (-not $voulues) { throw 'Aucune boîte lue pour ces domaines : rien n''est modifié.' }
    Dire "Lu dans Microsoft 365 : $(@($voulues | Where-Object { -not $_.partagee }).Count) boîte(s), $(@($voulues | Where-Object partagee).Count) boîte(s) partagée(s), $($listes.Count) liste(s)"
    # une lecture tronquée ne doit pas vider les listes de secours
    if (Test-Path -LiteralPath $FichierLecture) {
        $avant = Get-Content -LiteralPath $FichierLecture -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($voulues.Count * 2 -lt @($avant.boites).Count) { throw "Moins de la moitié des boîtes de la dernière lecture ($(@($avant.boites).Count)) : arrêt, à vérifier dans Microsoft 365." }
    }

    # domaines
    $domExistants = @{}
    foreach ($d in (Lire-Mailcow 'get/domain/all')) { $domExistants[$d.domain_name.ToLower()] = $d }
    foreach ($d in $Domaines) {
        $n = @($voulues | Where-Object { (Domaine-De $_.adresse) -eq $d }).Count
        $na = @(@($voulues) + @($listes) | ForEach-Object { $_.adresse; $_.alias } | Where-Object { $_ -and (Domaine-De $_) -eq $d } | Select-Object -Unique).Count
        $places = [Math]::Max(20, [int][Math]::Ceiling($n * 1.5)); $al = [Math]::Max(100, $na * 2)
        $limites = @{ mailboxes = $places; aliases = $al; defquota = $Quota; maxquota = $Quota; quota = $places * $Quota; active = 1 }
        $e = $domExistants[$d]
        if (-not $e) { $null = Faire cree "domaine $d ($places boîtes au plus)" 'add/domain' ($limites + @{ domain = $d; description = 'Secours Microsoft 365'; dkim_selector = 'secours'; key_size = 2048; gal = 1; restart_sogo = 1 }) }
        elseif ([int]$e.max_num_mboxes_for_domain -lt $n -or [int]$e.max_num_aliases_for_domain -lt $na) { $null = Faire modifie "domaine $d agrandi à $places boîtes" 'edit/domain' @{ items = @($d); attr = $limites } }
    }

    # boîtes, fermées à la connexion (active = 2) mais qui acceptent le courrier
    foreach ($b in $voulues) {
        $e = $enPlace[$b.adresse]
        if (-not $e) {
            $corps = @{ local_part = ($b.adresse -split '@')[0]; domain = (Domaine-De $b.adresse); name = $b.nom; quota = $Quota; active = 2; force_pw_update = 0 }
            if ($b.partagee) { $corps.shared = 1; $corps.active = 1; $corps.password = ''; $corps.password2 = '' }
            else { $corps.password = Nouveau-MotDePasse; $corps.password2 = $corps.password }
            $null = Faire cree "$(if ($b.partagee) { 'boîte partagée' } else { 'boîte' }) $($b.adresse)" 'add/mailbox' $corps
        } elseif ($b.nom -and $e.name -cne $b.nom) { $null = Faire modifie "$($b.adresse) renommée « $($b.nom) »" 'edit/mailbox' @{ items = @($b.adresse); attr = @{ name = $b.nom } } }
        else { $script:Compte.inchange++ }
    }

    # alias des boîtes et listes de distribution
    $alias = @{}
    foreach ($a in (Lire-Mailcow 'get/alias/all')) { $alias[$a.address.ToLower()] = $a }
    $adressesBoites = @($voulues.adresse)
    $aCreer = @(
        foreach ($b in $voulues) { foreach ($a in @($b.alias)) { if ($a -ne $b.adresse -and (& $garde $a)) { [pscustomobject]@{ adresse = $a; vers = @($b.adresse); interne = 0; envoi = 1; texte = "alias $a" } } } }
        foreach ($l in $listes) {
            $m = @($l.membres | Where-Object { $_ -and $_ -ne $l.adresse } | Select-Object -Unique)
            if (-not $m) { Dire "  - liste $($l.adresse) ignorée : aucun membre avec une adresse" DarkGray; continue }
            [pscustomobject]@{ adresse = $l.adresse; vers = $m; interne = [int][bool]$l.interne; envoi = 0; texte = "liste $($l.adresse) ($($m.Count) membre(s))" }
            foreach ($a in @($l.alias)) { if ($a -ne $l.adresse -and (& $garde $a)) { [pscustomobject]@{ adresse = $a; vers = $m; interne = [int][bool]$l.interne; envoi = 0; texte = "alias de liste $a" } } }
        }
    )
    foreach ($a in $aCreer) {
        if ($adressesBoites -contains $a.adresse) { continue }
        $e = $alias[$a.adresse]
        if (-not $e) { $null = Faire cree $a.texte 'add/alias' @{ address = $a.adresse; goto = ($a.vers -join ','); active = 1; internal = $a.interne; sender_allowed = $a.envoi; sogo_visible = $a.envoi; private_comment = 'Secours Microsoft 365' } }
        elseif ($e.private_comment -ne 'Secours Microsoft 365') { Dire "  - $($a.adresse) laissé tel quel : il a été créé à la main dans mailcow" DarkGray }
        elseif (-not (Meme ($e.goto -split ',') $a.vers)) { $null = Faire modifie "$($a.texte), membres mis à jour" 'edit/alias' @{ items = @($e.id); attr = @{ goto = ($a.vers -join ',') } } }
        else { $script:Compte.inchange++ }
    }

    # accès aux boîtes partagées : un groupe mailcow par boîte
    $groupes = @{}
    foreach ($g in (Lire-Mailcow 'get/mailbox-group/all')) { $groupes["$($g.domain)/$($g.name)".ToLower()] = $g }
    foreach ($b in @($voulues | Where-Object { $_.partagee -and @($_.acces).Count })) {
        $d = Domaine-De $b.adresse; $nom = "Accès $($b.adresse)"; $m = @($b.acces | Where-Object { $adressesBoites -contains $_ } | Select-Object -Unique)
        if (-not $m) { continue }
        $e = $groupes["$d/$nom".ToLower()]
        if (-not $e) { $null = Faire cree "accès à $($b.adresse) pour $($m.Count) personne(s)" 'add/mailbox-group' @{ domain = $d; name = $nom; description = 'Secours Microsoft 365'; members = $m; send_as = @($b.adresse); imap_grants = @(@{ owner = $b.adresse; rights = 'full'; subscribe = 1 }); active = 1 } }
        elseif (-not (Meme @($e.members.username) $m)) { $null = Faire modifie "accès à $($b.adresse) mis à jour" 'edit/mailbox-group' @{ items = @($e.id); attr = @{ members = $m } } }
        else { $script:Compte.inchange++ }
    }

    # présent dans mailcow mais plus dans Microsoft 365 : signalé, jamais supprimé
    $trop = @($enPlace.Keys | Where-Object { $adressesBoites -notcontains $_ } | Sort-Object)
    if ($trop) { Dire "À vérifier, ces boîtes ne sont plus dans Microsoft 365 : $($trop -join ', ')" Yellow }
    if (-not $Simulation) { ConvertTo-Json -InputObject $src -Depth 6 | Set-Content -LiteralPath $FichierLecture -Encoding UTF8 }
}

$c = $script:Compte
Dire "Terminé : $($c.cree) créé(s), $($c.modifie) modifié(s), $($c.inchange) inchangé(s), $($c.erreur) erreur(s)" $(if ($c.erreur) { 'Red' } else { 'White' })
if ($c.erreur) { exit 1 }
