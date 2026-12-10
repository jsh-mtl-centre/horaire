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

- **Générer les calendriers ICS** lit les CSV publics de Sheets, vérifie le résultat et joint le diff à l’exécution. Sur `main`, cochez **pousser** pour committer et pousser si le nombre de changements est compris entre 1 et le seuil choisi (2 par défaut).
- **Vérifier les calendriers ICS** contrôle la structure des fichiers et les liens de `calendars.json`. Elle se lance aussi sur les demandes de fusion qui touchent les calendriers ou leur configuration.

Un match qui apparaît dans plusieurs ICS compte une seule fois lorsqu’il a le même numéro, le même début et la même aréna. Un changement de créneau peut compter comme un retrait et un ajout. Au-delà du seuil, le diff reste téléchargeable dans l’exécution.

La synchronisation Spordle vers Sheets, la comparaison Spordle et l’aperçu privé sont des actions du dépôt `hockey-scheduler`. La génération dans `horaire` travaille sur le CSV déjà publié par Sheets.

Le push via le jeton GitHub Actions ne lance pas une reconstruction automatique de GitHub Pages. Pour une publication immédiate du site, le dépôt doit disposer d’un déploiement Pages déclenché explicitement.

## Viewers

**Interactive calendar**: https://jsh-mtl-centre.github.io/horaire/calendrier.html  
**Simple table view**: https://jsh-mtl-centre.github.io/horaire/simple.html

Both read from the same ICS sources. Cache: 10min.

## Tech

- GitHub Actions for automation
- GitHub Pages for hosting
- Vanilla JS for frontend
- Standard iCalendar format
