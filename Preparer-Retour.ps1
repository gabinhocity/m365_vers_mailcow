<#
.SYNOPSIS
  Autorise, puis retire, l'application qui recopie le courrier de secours dans Microsoft 365.
.DESCRIPTION
  Autoriser   Déclare l'application dans Exchange Online, lui donne accès aux boîtes et active IMAP si besoin.
  Retirer     Annule tout ce qu'« Autoriser » a changé.
  Il faut un administrateur Exchange. L'application peut lire toutes les boîtes autorisées :
  lancez Retirer dès que la copie est terminée, puis supprimez l'application dans Entra ID.
.LINK
  https://www.gabinhocity.eu/
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0)][ValidateSet('Autoriser', 'Retirer')][string]$Action,
    # ID d'application (client)
    [string]$Application,
    # ID d'objet lu dans « Applications d'entreprise », pas dans « Inscriptions d'applications »
    [string]$Objet,
    [string[]]$Boites,
    [string]$Lecture = (Join-Path $PSScriptRoot 'derniere-lecture.json'),
    [string]$Etat = (Join-Path $PSScriptRoot 'retour-etat.json'),
    [switch]$Simulation
)
$ErrorActionPreference = 'Stop'
if ($Action -eq 'Autoriser') {
    if (-not $Application -or -not $Objet) { throw 'Indiquez -Application et -Objet.' }
    if (Test-Path -LiteralPath $Etat) { throw "Une autorisation est déjà en cours ($Etat). Lancez d'abord Retirer." }
    if (-not $Boites) { $Boites = @((Get-Content -LiteralPath $Lecture -Raw -Encoding UTF8 | ConvertFrom-Json).boites.adresse) }
    if (-not $Boites) { throw 'Aucune boîte à autoriser.' }
} else {
    $e = Get-Content -LiteralPath $Etat -Raw -Encoding UTF8 | ConvertFrom-Json
}
if (-not (Get-Command Connect-ExchangeOnline -ErrorAction SilentlyContinue)) { throw 'Il manque le module Exchange : Install-Module ExchangeOnlineManagement -Scope CurrentUser' }
$p = @{ ShowBanner = $false }
if ((Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')) { $p.DisableWAM = $true }
Connect-ExchangeOnline @p
$echecs = 0
try {
    if ($Action -eq 'Autoriser') {
        $suivi = [ordered]@{ application = $Application; objet = $Objet; principal = $false; acces = @(); imap = @() }
        # l'état est écrit après chaque changement, pour pouvoir tout annuler même si le script s'arrête
        $noter = { if (-not $Simulation) { ConvertTo-Json -InputObject $suivi -Depth 4 | Set-Content -LiteralPath $Etat -Encoding UTF8 } }
        if (-not (Get-ServicePrincipal | Where-Object AppId -eq $Application)) {
            Write-Host "  + application déclarée dans Exchange"
            if (-not $Simulation) { $null = New-ServicePrincipal -AppId $Application -ObjectId $Objet -DisplayName 'Retour du courrier de secours'; $suivi.principal = $true; & $noter }
        }
        foreach ($b in $Boites) {
            try {
                $c = Get-CASMailbox -Identity $b
                if (-not $c.ImapEnabled) {
                    Write-Host "  ~ $b : IMAP activé le temps de la copie"
                    if (-not $Simulation) { Set-CASMailbox -Identity $b -ImapEnabled $true; $suivi.imap += $b; & $noter }
                }
                Write-Host "  + $b : accès donné"
                if (-not $Simulation) { $null = Add-MailboxPermission -Identity $b -User $Objet -AccessRights FullAccess -AutoMapping $false; $suivi.acces += $b; & $noter }
            } catch { $echecs++; Write-Host "  ! $b : $($_.Exception.Message)" -ForegroundColor Red }
        }
        Write-Host 'Les droits peuvent mettre plusieurs minutes à s''appliquer.'
    } else {
        foreach ($b in @($e.acces)) { if ($b) { try { Remove-MailboxPermission -Identity $b -User $e.objet -AccessRights FullAccess -Confirm:$false -WhatIf:$Simulation; Write-Host "  - $b : accès retiré" } catch { $echecs++; Write-Host "  ! $b : $($_.Exception.Message)" -ForegroundColor Red } } }
        foreach ($b in @($e.imap)) { if ($b) { try { Set-CASMailbox -Identity $b -ImapEnabled $false -WhatIf:$Simulation; Write-Host "  - $b : IMAP coupé comme avant" } catch { $echecs++; Write-Host "  ! $b : $($_.Exception.Message)" -ForegroundColor Red } } }
        if ($e.principal -and -not $echecs) { Remove-ServicePrincipal -Identity $e.objet -Confirm:$false -WhatIf:$Simulation; Write-Host '  - application retirée d''Exchange' }
        if (-not $echecs -and -not $Simulation) { Rename-Item -LiteralPath $Etat -NewName "retour-termine-$(Get-Date -Format 'yyyyMMdd-HHmmss').json" }
        Write-Host 'Supprimez maintenant l''application dans Entra ID, avec son secret.'
    }
} finally { Disconnect-ExchangeOnline -Confirm:$false }
if ($echecs) { Write-Host "$echecs erreur(s)." -ForegroundColor Red; exit 1 }
