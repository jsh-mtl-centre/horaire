# horaire

Versionnage et affichage des calendriers ICS pour Jeunes Sportifs Hochelaga.

## Structure

```
ics_groupes/     # ICS des groupes
ics_arenas/      # ICS des arénas
calendars.json   # Calendriers affichés sur le site avec leur couleur (« color »), et « avis » ajoutés aux calendriers d'un groupe remplacé (maintenu à la main)
```

## Usage

Dans l’onglet **Actions** du dépôt `horaire` :

- **Générer les calendriers ICS** lit les CSV publics de Sheets, vérifie le résultat et joint le diff à l’exécution. Sur `main`, lancez l’action sans paramètre. Si les vérifications réussissent, elle publie ensemble les fichiers ICS modifiés et les statistiques Spolbordle.
- **Vérifier les calendriers ICS** contrôle la structure des fichiers et les liens de `calendars.json`. Elle se lance aussi sur les demandes de fusion qui touchent les calendriers ou leur configuration.

Un match qui apparaît dans plusieurs ICS compte une seule fois lorsqu’il a le même numéro, le même début et la même aréna. Un changement de créneau peut compter comme un retrait et un ajout.

La synchronisation Spordle vers Sheets, la comparaison Spordle et l’aperçu privé sont des actions du dépôt `hockey-scheduler`. La génération dans `horaire` travaille sur le CSV déjà publié par Sheets.

## [Spolbordle](https://jsh-mtl-centre.github.io/horaire/spolbordle/)

Depuis la racine du dépôt, lancez `python generate_ics.py` avec Python 3.11+, pandas et les données de fuseaux horaires (`tzdata` sous Windows). Le script transmet à `generate_stats.py` les mêmes lignes que pour les calendriers, après exclusion des reports. Les propositions non confirmées sont exclues des statistiques. Les notes privées ne sont jamais exportées dans `spolbordle/stats.json`.

La page lit ce fichier et calcule les résultats des filtres dans le navigateur. La date de mise à jour change uniquement lorsque les données changent. La semaine courante suit l’heure de Montréal. Les coordonnées des arénas sont dans `arenas_points.json`. Au changement de saison, ajustez les bornes dans `generate_stats.py` et les titres dans la page et son script.

Après un push automatique, le workflow demande explicitement une reconstruction Pages depuis la branche de publication.

## Viewers

**Interactive calendar**: https://jsh-mtl-centre.github.io/horaire/calendrier.html  
**Simple table view**: https://jsh-mtl-centre.github.io/horaire/simple.html

Both read from the same ICS sources. Cache: 10min.

## Tech

- GitHub Actions for automation
- GitHub Pages for hosting
- Vanilla JS for frontend
- Standard iCalendar format
