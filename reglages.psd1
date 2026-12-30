@{
    # Adresse de la messagerie de secours, sans barre finale
    Serveur      = 'https://secours.exemple.fr'

    # Domaines à copier (ceux de vos adresses, pas onmicrosoft.com)
    Domaines     = @('exemple.fr')

    # Taille de chaque boîte de secours, en Mo
    QuotaMo      = 2048

    # Pour la tâche planifiée seulement : application Entra ID et certificat.
    # Laissez vide pour une connexion à la main.
    Application  = ''
    Certificat   = ''
    Organisation = ''
}
