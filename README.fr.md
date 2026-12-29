<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/banner-dark.png">
    <img src="docs/banner-light.png" alt="Sheets to Slides: one checked row, one finished slide" width="100%">
  </picture>
</p>

<p align="center"><a href="README.md">English</a> · <b>Français</b></p>

Badges, fiches clients, présentations d'équipe : la même diapo, cinquante fois, avec un nom différent. Le copier-coller prend un après-midi, et il reste toujours une coquille.

**Cet outil remplit les diapos depuis ton tableur.** Dessine une diapo, coche les lignes voulues, et récupère un fichier Google Slides avec une diapo par ligne.

> ⭐ **Cet outil te serait utile ?** [Mets une étoile au dépôt](https://github.com/Jayzonne/Google-Sheets-to-Slides-Generator) pour aider d'autres personnes à le trouver.

## Coche les lignes, récupère les diapos

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/demo-fr-dark.gif">
  <img src="docs/demo-fr-light.gif" alt="Des lignes sont cochées, Generate slides est choisi, et une diapo apparaît par ligne" width="100%">
</picture>

Seules les lignes cochées sont utilisées, dans l'ordre du tableur. Un résumé te demande confirmation avant toute création.

## Dessine une seule fois

Ton modèle est un fichier Google Slides ordinaire. Là où une valeur doit apparaître, écris le nom de la colonne entre doubles accolades : `{{firstName}}`, `{{company}}`. Ajoute une colonne au tableur et tu as un nouveau champ.

## Ajoute photos et logos

Choisis **Add image**, puis indique la colonne qui contient un ID de fichier Drive ou une adresse web. L'image prend la place, la taille et la rotation de son champ. Elle peut tenir dedans (`CONTAIN`), remplir l'espace (`COVER`) ou s'étirer (`STRETCH`).

*L'animation est une illustration avec des données d'exemple.*

## Installer

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/install-fr-dark.png">
  <img src="docs/install-fr-light.png" alt="Les quatre étapes d'installation en images" width="100%">
</picture>

Il te faut un compte Google.

1. Dans un nouveau Google Sheets, ouvre **Extensions → Apps Script**.
2. Crée un fichier pour chaque fichier `.gs` de ce dépôt, colle son contenu et enregistre.
3. Recharge le tableur. Dans le nouveau menu **Manage the sheet**, choisis **Restruct the template**.
4. Dans l'onglet `Configuration`, remplis `TEMPLATE_SLIDES_ID` et `OUTPUT_FOLDER_ID`. Les deux ID se trouvent dans l'adresse du fichier et du dossier.
5. Remplis l'onglet `database`, coche des lignes, puis choisis **Generate slides**.

## Réglages

| Réglage | Rôle | Par défaut |
| --- | --- | --- |
| `TEMPLATE_SLIDES_ID` | Le modèle Google Slides | |
| `OUTPUT_FOLDER_ID` | Le dossier Drive du résultat | |
| `SOURCE_SHEET_NAME` | L'onglet qui contient tes données | `database` |
| `OUTPUT_FILE_NAME` | Le nom du nouveau fichier | `Generated Slides - {{date}}` |
| `START_ROW` | La première ligne de données | `2` |
| `TEMPLATE_SLIDE_INDEX` | La diapo du modèle à copier | `1` |

## Bon à savoir

- **Restruct the template** supprime les onglets `Configuration` et `database`, puis les recrée. Copie d'abord tes données.
- Ton modèle n'est jamais modifié : chaque génération part d'une nouvelle copie.
- Une seule diapo du modèle sert de base.
- La colonne A est réservée aux cases **To generate**. Elles restent cochées après une génération.
- Pour un ordre des calques exact, ne groupe pas un champ image avec d'autres formes.

## Comment ça marche

Sept fichiers Apps Script, sans bibliothèque ni serveur. Le script copie ton modèle, duplique la diapo de base pour chaque ligne cochée, remplace les champs, puis retire la diapo de base.

## Contribuer

[Ouvre un ticket](https://github.com/Jayzonne/Google-Sheets-to-Slides-Generator/issues) si un champ n'est pas remplacé ou si une image tombe au mauvais endroit.


## Licence

[MIT](LICENSE)

<a href="https://github.com/Jayzonne/Google-Sheets-to-Slides-Generator">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/star-fr-dark.png">
    <img src="docs/star-fr-light.png" alt="Mettre une étoile à ce projet sur GitHub" width="100%">
  </picture>
</a>
