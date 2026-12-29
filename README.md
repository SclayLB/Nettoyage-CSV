# Prototype catalogue pièces détachées

Prototype Python sans dépendance pour nettoyer un catalogue CSV, détecter les anomalies et comparer deux versions.

## Colonnes attendues

`reference`, `marque`, `designation`, `compatibilite`, `prix`, `stock`

Le CSV peut être séparé par des virgules ou des points-virgules. Un export Excel en CSV convient.

## Nettoyage

```bash
python3 catalogue.py exemple_catalogue.csv --sortie catalogue_nettoye.csv --rapport rapport_catalogue.json
```

## Nettoyage et comparaison avec une version précédente

```bash
python3 catalogue.py exemple_catalogue.csv --precedent exemple_precedent.csv --sortie catalogue_nettoye.csv --rapport rapport_catalogue.json
```

## Tests

```bash
python3 -m unittest -v
```
