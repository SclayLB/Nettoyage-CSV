import argparse
import csv
import json
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

COLONNES = ["reference", "marque", "designation", "compatibilite", "prix", "stock"]
ESPACES = re.compile(r"\s+")
NON_ALNUM = re.compile(r"[^A-Z0-9]")
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_PACK = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CHAMPS_COMPARES = ["designation", "compatibilite", "prix", "stock"]


def normaliser_texte(valeur):
    texte = "" if valeur is None else str(valeur)
    return ESPACES.sub(" ", texte).strip()


def normaliser_cle(valeur):
    texte = unicodedata.normalize("NFKD", normaliser_texte(valeur).upper())
    texte = "".join(caractere for caractere in texte if not unicodedata.combining(caractere))
    return NON_ALNUM.sub("", texte)


def cle_produit(produit):
    return normaliser_cle(produit["marque"]) + "|" + normaliser_cle(produit["reference"])


def parse_prix(valeur):
    texte = valeur.replace("€", "").replace(" ", "").replace(",", ".")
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
    if not valeur:
        return None, "stock_manquant"
    try:
        stock = int(valeur)
    except ValueError:
        return None, "stock_invalide"
    if stock < 0:
        return None, "stock_invalide"
    return stock, None


def index_colonne(reference):
    lettres = ""
    for caractere in reference:
        if not caractere.isalpha():
            break
        lettres += caractere.upper()
    if not lettres:
        return None
    index = 0
    for caractere in lettres:
        index = index * 26 + ord(caractere) - ord("A") + 1
    return index - 1


def valeur_cellule(cellule, chaines_partagees):
    type_cellule = cellule.attrib.get("t")
    if type_cellule == "inlineStr":
        return "".join(texte.text or "" for texte in cellule.iter(f"{NS}t"))
    valeur = cellule.find(f"{NS}v")
    if valeur is None or valeur.text is None:
        return ""
    if type_cellule == "s":
        return chaines_partagees[int(valeur.text)]
    return valeur.text


def lire_xlsx(chemin):
    try:
        with zipfile.ZipFile(chemin) as archive:
            classeur = ET.fromstring(archive.read("xl/workbook.xml"))
            feuille = classeur.find(f"{NS}sheets/{NS}sheet")
            if feuille is None:
                raise ValueError("Le classeur XLSX ne contient aucune feuille.")
            relation_id = feuille.attrib[f"{NS_REL}id"]
            relations = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
            cible = None
            for relation in relations.findall(f"{NS_PACK}Relationship"):
                if relation.attrib.get("Id") == relation_id:
                    cible = relation.attrib["Target"]
                    break
            if cible is None:
                raise ValueError("Feuille XLSX introuvable.")
            chemin_feuille = cible.lstrip("/")
            if not chemin_feuille.startswith("xl/"):
                chemin_feuille = "xl/" + chemin_feuille
            chaines_partagees = []
            if "xl/sharedStrings.xml" in archive.namelist():
                racine = ET.fromstring(archive.read("xl/sharedStrings.xml"))
                for item in racine.findall(f"{NS}si"):
                    chaines_partagees.append(
                        "".join(texte.text or "" for texte in item.iter(f"{NS}t"))
                    )
            feuille_xml = ET.fromstring(archive.read(chemin_feuille))
            lignes = []
            for ligne in feuille_xml.findall(f"{NS}sheetData/{NS}row"):
                valeurs = []
                for cellule in ligne.findall(f"{NS}c"):
                    index = index_colonne(cellule.attrib.get("r", ""))
                    if index is None:
                        index = len(valeurs)
                    while len(valeurs) <= index:
                        valeurs.append("")
                    valeurs[index] = valeur_cellule(cellule, chaines_partagees)
                if valeurs:
                    lignes.append(valeurs)
            return lignes
    except (KeyError, IndexError, ET.ParseError, zipfile.BadZipFile) as erreur:
        raise ValueError("Impossible de lire le fichier XLSX.") from erreur


def lire_csv(chemin):
    with open(chemin, encoding="utf-8-sig", newline="") as fichier:
        echantillon = fichier.read(4096)
        fichier.seek(0)
        try:
            dialecte = csv.Sniffer().sniff(echantillon, delimiters=",;")
        except csv.Error:
            dialecte = csv.excel
        lecteur = csv.reader(fichier, dialect=dialecte)
        return [
            ligne
            for ligne in lecteur
            if any(valeur.strip() for valeur in ligne)
        ]


def produits_depuis_lignes(lignes):
    if not lignes:
        raise ValueError("Le fichier est vide.")
    entetes = {normaliser_cle(nom): index for index, nom in enumerate(lignes[0])}
    indices = {}
    manquantes = []
    for colonne in COLONNES:
        cle = normaliser_cle(colonne)
        if cle in entetes:
            indices[colonne] = entetes[cle]
        else:
            manquantes.append(colonne)
    if manquantes:
        raise ValueError("Colonnes manquantes : " + ", ".join(manquantes))
    produits = []
    for numero_ligne, ligne in enumerate(lignes[1:], start=2):
        produit = {
            colonne: normaliser_texte(ligne[index] if index < len(ligne) else "")
            for colonne, index in indices.items()
        }
        produits.append((numero_ligne, produit))
    return produits


def lire_fichier(chemin):
    if str(chemin).lower().endswith(".xlsx"):
        return produits_depuis_lignes(lire_xlsx(chemin))
    return produits_depuis_lignes(lire_csv(chemin))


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

    def ajouter_erreur(numero_ligne, reference, type_erreur, message):
        erreurs.append({
            "ligne": numero_ligne,
            "reference": reference,
            "type": type_erreur,
            "message": message,
        })

    for numero_ligne, brut in produits:
        reference = brut["reference"].upper()
        if not reference:
            ajouter_erreur(
                numero_ligne,
                "",
                "reference_manquante",
                "Ligne exclue : référence absente.",
            )
            statistiques["lignes_exclues"] += 1
            continue
        produit = {
            "reference": reference,
            "marque": brut["marque"].upper(),
            "designation": brut["designation"],
            "compatibilite": brut["compatibilite"],
            "prix": "",
            "stock": "",
        }
        cle = cle_produit(produit)
        if cle in vues:
            ajouter_erreur(
                numero_ligne,
                reference,
                "doublon",
                f"Doublon de la ligne {vues[cle]} ; ligne ignorée.",
            )
            statistiques["doublons_supprimes"] += 1
            continue
        vues[cle] = numero_ligne
        if not produit["marque"]:
            ajouter_erreur(
                numero_ligne,
                reference,
                "marque_manquante",
                "Marque absente.",
            )
        prix, erreur_prix = parse_prix(brut["prix"])
        if erreur_prix:
            ajouter_erreur(
                numero_ligne,
                reference,
                erreur_prix,
                "Prix absent ou invalide ; cellule laissée vide.",
            )
        else:
            produit["prix"] = f"{prix:.2f}"
        stock, erreur_stock = parse_stock(brut["stock"])
        if erreur_stock:
            ajouter_erreur(
                numero_ligne,
                reference,
                erreur_stock,
                "Stock absent ou invalide ; cellule laissée vide.",
            )
        else:
            produit["stock"] = str(stock)
        nettoyes.append(produit)
    statistiques["lignes_conservees"] = len(nettoyes)
    statistiques["erreurs_detectees"] = len(erreurs)
    return nettoyes, erreurs, statistiques


def identite(produit):
    return {"reference": produit["reference"], "marque": produit["marque"]}


def comparer(precedents, actuels):
    avant = {cle_produit(produit): produit for produit in precedents}
    apres = {cle_produit(produit): produit for produit in actuels}
    nouveaux = []
    modifies = []
    for cle, produit in apres.items():
        if cle not in avant:
            nouveaux.append(identite(produit))
            continue
        changements = [
            {
                "champ": champ,
                "avant": avant[cle].get(champ, ""),
                "apres": produit.get(champ, ""),
            }
            for champ in CHAMPS_COMPARES
            if avant[cle].get(champ, "") != produit.get(champ, "")
        ]
        if changements:
            modifies.append({**identite(produit), "changements": changements})
    supprimes = [
        identite(produit)
        for cle, produit in avant.items()
        if cle not in apres
    ]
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


def ecrire_catalogue(chemin, produits):
    with open(chemin, "w", encoding="utf-8-sig", newline="") as fichier:
        writer = csv.writer(fichier, delimiter=";", lineterminator="\n")
        writer.writerow(COLONNES)
        writer.writerows(
            [produit[colonne] for colonne in COLONNES] for produit in produits
        )


def main():
    parseur = argparse.ArgumentParser(description="Nettoie et compare un catalogue de pièces détachées.")
    parseur.add_argument("entree", help="CSV ou XLSX d'entrée")
    parseur.add_argument("--sortie", default="catalogue_nettoye.csv", help="CSV nettoyé")
    parseur.add_argument("--rapport", default="rapport_catalogue.json", help="Rapport JSON")
    parseur.add_argument("--precedent", help="CSV ou XLSX précédent pour la comparaison")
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
