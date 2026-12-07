# Carte des cinémas Cinéville

Page publique : https://cineville-signatures.github.io/carte/

La page est régénérée **toutes les heures** à partir du référentiel des salles (fichier Google privé,
jamais publié). Il suffit de modifier le référentiel : la carte suit dans l'heure.

- Onglets publiés : « Cinémas » et « Salles (détail) ». Les colonnes Remarques, À vérifier et
  Évolution prévue ne sont pas publiées.
- L'onglet « Contacts (interne) » n'est jamais publié. Il sert seulement de garde-fou : si un portable
  ou un mail perso se retrouvait dans la page, la publication est bloquée et l'ancienne version reste en ligne.
- Nouveau cinéma : ajouter une ligne dans « Cinémas » (avec Commune et Code postal) et ses salles dans
  « Salles (détail) ». Sa position est trouvée automatiquement (Base Adresse Nationale), ou prise dans
  les colonnes Latitude / Longitude si elles sont remplies.
- Photo d'un cinéma : coller un lien dans la colonne « Lien photos » de l'onglet Cinémas (lien web, ou lien Google Drive partagé « tous les utilisateurs disposant du lien »). Sans lien, pas d'emplacement photo.
- Publier tout de suite : onglet **Actions** › « Publier la carte » › **Run workflow**.

Réglages (une seule fois) : secrets `GOOGLE_SA_KEY` (clé JSON du compte de service Google, lecture seule)
et `REFERENTIEL_ID` (identifiant du fichier), et Settings › Pages › Source = GitHub Actions.

Fichiers : `generer.py` (lecture du référentiel et fabrication de la page), `gabarit.html` (la page),
`ressources/` (fond de carte, logos, pictos, positions des cinémas), `donnees-publiees.json`
(copie de ce qui est en ligne).
