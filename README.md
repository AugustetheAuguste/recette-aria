# Recette ARIA

27 cahiers de recette Excel pour tester l'assistant ARIA : 15 sur la lecture de fichiers (`FIC`), 12 sur les bases de connaissances (`BC`).

- `Recette_ARIA/FIC/<cahier>/` et `Recette_ARIA/BC/<cahier>/` : l'Excel du cahier et son dossier `jdd/` (jeux de données). La colonne « Jeu de données » est relative à ce `jdd/`.
- `kit/` : script de génération du kit de fichiers de test et corrigé d'origine.
- `scripts/` : génération des cahiers (`construire_cas.py`, `produire_excel.py`).

## Fichiers volumineux non versionnés
`lourd/` (fichiers d'environ 20 Mo) et `limites/taille/` (PDF de 5 à 100 Mo) dépassent les limites de GitHub. Pour les régénérer (environ 4 minutes, mêmes faits grâce à la graine) :

```
pip install python-docx openpyxl python-pptx reportlab Pillow numpy
python kit/generer_kit.py
```
Copier ensuite les dossiers `lourd/` et `limites/taille/` produits dans le `jdd/` des cahiers concernés (`FIC-LTA`, `FIC-TRV`, et les cahiers par format).

Toutes les données du kit sont fictives. Le corpus public (`corpus_public`) reprend des documents publics Agirc-Arrco, service-public.fr et Légifrance, tels que téléchargés le 26/11/2026.
