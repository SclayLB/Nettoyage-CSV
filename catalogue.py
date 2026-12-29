import argparse
import csv
import json
import re
import unicodedata
from pathlib import Path

COLONNES = ["reference", "marque", "designation", "compatibilite", "prix", "stock"]


def normaliser_texte(valeur):
    return re.sub(r"\s+", " ", valeur or "").strip()


def normaliser_cle(valeur):
    texte = unicodedata.normalize("NFKD", normaliser_texte(valeur).upper())
    texte = "".join(caractere for caractere in texte if not unicodedata.combining(caractere))
    return re.sub(r"[^A-Z0-9]", "", texte)


def cle_produit(produit):
    return normaliser_cle(produit["marque"]) + "|" + normaliser_cle(produit["reference"])


def parse_prix(valeur):
    texte = normaliser_texte(valeur).replace("€", "").replace(" ", "").replace(",", ".")
    if not texte:
        return None, "prix_manquant"
    try:
        prix = float(texte)
    except ValueError:
        return None, "prix_invalide"
    if prix < 0:
        return None, "prix_invalide"
    return prix, None


def parse_stock(valeur):
    texte = normaliser_texte(valeur)
    if not texte:
        return None, "stock_manquant"
    try:
        stock = int(texte)
    except ValueError:
        return None, "stock_invalide"
    if stock < 0:
        return None, "stock_invalide"
    return stock, None


def lire_fichier(chemin):
    with open(chemin, encoding="utf-8-sig", newline="") as fichier:
        echantillon = fichier.read(4096)
        fichier.seek(0)
        try:
            dialecte = csv.Sniffer().sniff(echantillon, delimiters=",;")
        except csv.Error:
            dialecte = csv.excel
        lecteur = csv.DictReader(fichier, dialect=dialecte)
        if lecteur.fieldnames is None:
            raise ValueError("Le fichier CSV est vide.")
        entetes = {normaliser_cle(nom): nom for nom in lecteur.fieldnames}
        manquantes = [colonne for colonne in COLONNES if normaliser_cle(colonne) not in entetes]
        if manquantes:
            raise ValueError("Colonnes manquantes : " + ", ".join(manquantes))
        produits = []
        for numero_ligne, ligne in enumerate(lecteur, start=2):
            produit = {
                colonne: normaliser_texte(ligne.get(entetes[normaliser_cle(colonne)], ""))
                for colonne in COLONNES
            }
            produits.append((numero_ligne, produit))
        return produits


def nettoyer(produits):
    nettoyes = []
    erreurs = []
    vues = {}
    statistiques = {
        "lignes_lues": len(produits),
        "lignes_conservees": 0,
        "doublons_supprimes": 0,
        "lignes_exclues": 0,
        "erreurs_detectees": 0,
    }
    for numero_ligne, brut in produits:
        reference = normaliser_texte(brut["reference"]).upper()
        if not reference:
            erreurs.append({
                "ligne": numero_ligne,
                "reference": "",
                "type": "reference_manquante",
                "message": "Ligne exclue : référence absente.",
            })
            statistiques["lignes_exclues"] += 1
            continue
        produit = {
            "reference": reference,
            "marque": normaliser_texte(brut["marque"]).upper(),
            "designation": normaliser_texte(brut["designation"]),
            "compatibilite": normaliser_texte(brut["compatibilite"]),
            "prix": "",
            "stock": "",
        }
        cle = cle_produit(produit)
        if cle in vues:
            erreurs.append({
                "ligne": numero_ligne,
                "reference": reference,
                "type": "doublon",
                "message": f"Doublon de la ligne {vues[cle]} ; ligne ignorée.",
            })
            statistiques["doublons_supprimes"] += 1
            continue
        vues[cle] = numero_ligne
        if not produit["marque"]:
            erreurs.append({
                "ligne": numero_ligne,
                "reference": reference,
                "type": "marque_manquante",
                "message": "Marque absente.",
            })
        prix, erreur_prix = parse_prix(brut["prix"])
        if erreur_prix:
            erreurs.append({
                "ligne": numero_ligne,
                "reference": reference,
                "type": erreur_prix,
                "message": "Prix absent ou invalide ; cellule laissée vide.",
            })
        else:
            produit["prix"] = f"{prix:.2f}"
        stock, erreur_stock = parse_stock(brut["stock"])
        if erreur_stock:
            erreurs.append({
                "ligne": numero_ligne,
                "reference": reference,
                "type": erreur_stock,
                "message": "Stock absent ou invalide ; cellule laissée vide.",
            })
        else:
            produit["stock"] = str(stock)
        nettoyes.append(produit)
    statistiques["lignes_conservees"] = len(nettoyes)
    statistiques["erreurs_detectees"] = len(erreurs)
    return nettoyes, erreurs, statistiques


def ecrire_catalogue(chemin, produits):
    with open(chemin, "w", encoding="utf-8-sig", newline="") as fichier:
        writer = csv.DictWriter(fichier, fieldnames=COLONNES, delimiter=";", lineterminator="\n")
        writer.writeheader()
        writer.writerows(produits)


def comparer(precedents, actuels):
    avant = {cle_produit(produit): produit for produit in precedents}
    apres = {cle_produit(produit): produit for produit in actuels}
    nouveaux = []
    supprimes = []
    modifies = []
    for cle, produit in apres.items():
        if cle not in avant:
            nouveaux.append({"reference": produit["reference"], "marque": produit["marque"]})
            continue
        changements = []
        for champ in ["designation", "compatibilite", "prix", "stock"]:
            valeur_avant = avant[cle].get(champ, "")
            valeur_apres = produit.get(champ, "")
            if valeur_avant != valeur_apres:
                changements.append({"champ": champ, "avant": valeur_avant, "apres": valeur_apres})
        if changements:
            modifies.append({
                "reference": produit["reference"],
                "marque": produit["marque"],
                "changements": changements,
            })
    for cle, produit in avant.items():
        if cle not in apres:
            supprimes.append({"reference": produit["reference"], "marque": produit["marque"]})
    return {
        "resume": {
            "nouveaux": len(nouveaux),
            "supprimes": len(supprimes),
            "modifies": len(modifies),
        },
        "details": {
            "nouveaux": nouveaux,
            "supprimes": supprimes,
            "modifies": modifies,
        },
    }


def main():
    parseur = argparse.ArgumentParser(description="Nettoie et compare un catalogue de pièces détachées.")
    parseur.add_argument("entree", help="CSV d'entrée")
    parseur.add_argument("--sortie", default="catalogue_nettoye.csv", help="CSV nettoyé")
    parseur.add_argument("--rapport", default="rapport_catalogue.json", help="Rapport JSON")
    parseur.add_argument("--precedent", help="CSV nettoyé précédent pour la comparaison")
    arguments = parseur.parse_args()
    try:
        produits = lire_fichier(arguments.entree)
        nettoyes, erreurs, statistiques = nettoyer(produits)
        ecrire_catalogue(arguments.sortie, nettoyes)
        rapport = {"statistiques": statistiques, "erreurs": erreurs}
        if arguments.precedent:
            precedents, _, _ = nettoyer(lire_fichier(arguments.precedent))
            rapport["comparaison"] = comparer(precedents, nettoyes)
        Path(arguments.rapport).write_text(
            json.dumps(rapport, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except (OSError, ValueError, csv.Error) as erreur:
        parseur.exit(1, f"Erreur : {erreur}\n")
    resume = {
        "catalogue_nettoye": arguments.sortie,
        "rapport": arguments.rapport,
        **statistiques,
    }
    if arguments.precedent:
        resume["comparaison"] = rapport["comparaison"]["resume"]
    print(json.dumps(resume, ensure_ascii=False))


if __name__ == "__main__":
    main()
