# DBApp Studio — prototype

Prototype web responsive de DadeBureautikApp : import d’un classeur `.xlsx` ou d’un fichier `.csv`, détection de feuilles/colonnes/types, puis génération d’un aperçu de mini-application.

## Lancer en local

Prérequis : Python 3.10+ et `openpyxl`.

```bash
python3 server.py
```

Ouvrir ensuite `http://localhost:8000`.

## Ce que le prototype fait

- Import XLSX/CSV (maximum 12 Mo) avec sélection de feuille.
- Détection automatique des en-têtes et types de données.
- Tableau de bord filtrable/recherchable, ou formulaire si la feuille contient peu de lignes.
- Aperçu responsive, changement de couleur, export CSV des lignes visibles.
- Exemple interactif avec données fictives.

## Limites explicites

Le fichier est analysé en mémoire et n’est pas écrit sur disque ni conservé après l’analyse. La démo n’a pas encore d’authentification, de sauvegarde persistante, de base de données, de stockage de fichiers, de publication URL ni de traitement de macros/formules. Les formules Excel ne sont pas exécutées ni recalculées; les valeurs enregistrées dans le classeur sont utilisées lorsqu’elles sont disponibles.
