# Outil de refacturation

Petite application web qui transforme un fichier Excel de ventes/prestations en un
fichier Excel récapitulatif de refacturation (totaux HT, TVA et TTC par client et par mois).

## Explorateur Excel autonome — AUCUNE installation requise

Le fichier **`explorateur-excel.html`** est une application complète contenue dans un seul
fichier HTML : téléchargez-le, double-cliquez dessus et il s'ouvre dans votre navigateur.
Aucune installation de Python, de Git ou de quoi que ce soit. Vos fichiers Excel restent
sur votre ordinateur (tout est traité localement, dans le navigateur).

1. Téléchargez `explorateur-excel.html` (sur GitHub : ouvrez le fichier puis cliquez sur
   « Raw », ou téléchargez le ZIP du projet et extrayez-le).
2. Double-cliquez sur `explorateur-excel.html`.
3. Choisissez un fichier `.xlsx`, puis : aperçu des feuilles, renommage de colonnes,
   sélection des colonnes, remplissage des vides, suppression des doublons, et
   téléchargement du résultat en `.xlsx`, `.csv` (point-virgule, UTF-8) ou `.json`.

## Lancement en un clic (Windows, sans ligne de commande)

1. **Installer Python une fois pour toutes** : https://www.python.org/downloads/
   Pendant l'installation, **cochez la case « Add python.exe to PATH »**.
2. **Télécharger le projet** : cliquez sur
   https://github.com/stephanechabanne59/outil-refacturation/archive/refs/heads/main.zip
   puis décompressez le ZIP téléchargé (clic droit → « Extraire tout »).
3. **Double-cliquer sur `lancer.bat`** dans le dossier extrait : les dépendances
   s'installent automatiquement et le navigateur s'ouvre tout seul sur l'explorateur Excel
   (http://127.0.0.1:5000/explorateur). Pour arrêter : fermer la fenêtre noire.

## Installation (ligne de commande)

```bash
pip install -r requirements.txt
```

## Lancement

```bash
python app.py
```

Puis ouvrir http://127.0.0.1:5000, déposer le fichier Excel et télécharger le récapitulatif.

## Format du fichier Excel attendu

La ligne d'en-têtes est détectée automatiquement (par défaut, la première ligne contenant
au moins deux colonnes reconnues parmi les 15 premières lignes). Si besoin, vous pouvez
forcer la ligne des en-têtes dans le formulaire (ex : `4` si les intitulés sont en ligne 4).

Les en-têtes sont détectés automatiquement (accents et casse ignorés). Colonnes reconnues :

| Champ | Exemples d'en-têtes reconnus |
|---|---|
| Date | `Date`, `Date de facture`, `Date de vente` |
| Client | `Client`, `Nom client`, `Raison sociale` |
| Description | `Prestation`, `Description`, `Libellé`, `Produit` |
| Quantité | `Quantité`, `Qté`, `Qty` |
| Prix unitaire HT | `Prix unitaire HT`, `PU HT`, `Tarif` |
| Montant HT | `Montant HT`, `Total HT` |
| Montant TVA | `Montant TVA`, `Total TVA` |
| Taux de TVA | `Taux de TVA`, `TVA` (20 ou 0,20) |

Règles de calcul :

- Si le montant HT manque, il est calculé `Quantité × Prix unitaire HT` (quantité = 1 par défaut).
- Si le taux de TVA manque, il vaut 20 % (sauf si un montant de TVA est fourni, auquel cas le taux est déduit).
- Un taux saisi entre 0 et 1 (ex : 0,20) est interprété comme un pourcentage (20 %).

## Résultat

Le fichier Excel généré contient trois feuilles : `Récap par client`, `Récap par mois` et `Détail`.

## Format grand livre comptable (Cegid)

Si le fichier est un export de grand livre (colonnes `Débit`, `Crédit`, `Solde` détectées,
en-têtes souvent en ligne 4), l'outil affiche d'abord la liste des lignes
« Total compte … » avec une **case à cocher par compte**. Après validation, il produit un
fichier avec deux feuilles : `Récap par compte` (comptes cochés uniquement : nb d'écritures,
total débit, total crédit, solde final) et `Écritures` (détail des écritures correspondantes).

## Explorateur Excel (aperçu, transformation, conversion)

Depuis la page d'accueil, le lien « explorateur Excel » (ou l'URL
http://127.0.0.1:5000/explorateur) ouvre une interface générique pour tout fichier
`.xlsx`/`.xls` :

1. Déposez le fichier : la liste des feuilles s'affiche (nombre de lignes et de colonnes).
2. Choisissez une feuille et éventuellement la ligne des en-têtes, puis visualisez
   l'aperçu (50 premières lignes).
3. Appliquez des traitements : ne garder que certaines colonnes, renommer des colonnes
   (une par ligne, format `Ancien nom = Nouveau nom`), remplir les valeurs vides,
   supprimer les doublons.
4. Choisissez le format de sortie (`.xlsx`, `.csv` en UTF-8 avec point-virgule, ou
   `.json`) et téléchargez le fichier transformé.

## Tests

```bash
pytest
```
