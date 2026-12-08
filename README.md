# DBApp Studio — prototype

Prototype web responsive de DadeBureautikApp : import d’un classeur `.xlsx` ou d’un fichier `.csv`, détection de feuilles/colonnes/types, puis génération d’un aperçu de mini-application (tableau de bord ou formulaire).

## Lancer en local

Prérequis : Python 3.10+ et `openpyxl`.

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 server.py
```

Ouvrir ensuite `http://localhost:8000`. Le port est configurable avec la variable d’environnement `PORT`.

## Ce que le prototype fait

- Import XLSX/CSV (maximum 12 Mo) avec sélection de feuille.
- Détection automatique de la ligne d’en-tête (titres fusionnés et lignes vides ignorés).
- Détection des types de colonnes : nombre, date, catégorie, oui/non, texte.
- Montants au format local (`1 500 FCFA`, `12,50 €`, `1.234,56`) convertis en nombres pour les totaux.
- Identifiants préservés en texte : numéros de téléphone (`0102030405`), codes postaux, références.
- CSV : délimiteurs détectés (`;`, `,`, tabulation, `|`), encodages UTF-8, UTF-16, Windows-1252/Latin-1.
- Tableau de bord filtrable/recherchable, ou formulaire si la feuille contient peu de lignes.
- Bascule manuelle entre tableau de bord et formulaire dans l’éditeur.
- Aperçu responsive, changement de couleur d’accent, export CSV des lignes visibles.
- Exemple interactif avec données fictives.

## Limites explicites

Le fichier est analysé en mémoire et n’est pas écrit sur disque ni conservé après l’analyse. La démo n’a pas encore d’authentification, de sauvegarde persistante, de base de données, de stockage de fichiers, de publication URL ni de traitement de macros/formules. Les formules Excel ne sont pas exécutées ni recalculées : les valeurs enregistrées dans le classeur sont utilisées lorsqu’elles sont disponibles, sinon la formule est affichée en texte.

Seules les 6 premières feuilles visibles sont proposées, dans la limite de 2 000 lignes et 40 colonnes par feuille ; les feuilles masquées sont ignorées.

## Sécurité

Le serveur ne sert que `index.html` et des ressources statiques explicitement autorisées : les fichiers du dépôt (`.git`, `server.py`, `requirements.txt`, `.venv`…) ne sont pas exposés.

## Déploiement sur Vercel

Le dépôt contient deux cibles qui partagent la même logique d'analyse (`analyzer.py`) :

- `server.py` — serveur local complet (HTML + API) pour le développement ;
- `api/analyze.py` — fonction serverless Python pour Vercel (route `POST /api/analyze`).

`vercel.json` sert `index.html` en statique, installe `requirements.txt` et augmente la durée maximale de la fonction à 30 s (analyse de fichiers jusqu'à 12 Mo).

```bash
vercel            # déploiement de prévisualisation
vercel --prod     # mise en production
```
