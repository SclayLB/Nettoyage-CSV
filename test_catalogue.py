import tempfile
import unittest
import zipfile
from pathlib import Path

from catalogue import comparer, lire_fichier, nettoyer

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def ecrire_xlsx(chemin, lignes):
    chaines = []
    index_chain = {}
    rows_xml = []
    for numero_ligne, ligne in enumerate(lignes, start=1):
        cellules = []
        for index_colonne, valeur in enumerate(ligne):
            if valeur == "":
                continue
            reference = f"{chr(65 + index_colonne)}{numero_ligne}"
            if isinstance(valeur, (int, float)):
                cellules.append(f'<c r="{reference}"><v>{valeur}</v></c>')
            else:
                if valeur not in index_chain:
                    index_chain[valeur] = len(chaines)
                    chaines.append(valeur)
                cellules.append(f'<c r="{reference}" t="s"><v>{index_chain[valeur]}</v></c>')
        rows_xml.append(f'<row r="{numero_ligne}">' + "".join(cellules) + "</row>")
    chaines_xml = "".join(
        f'<si><t xml:space="preserve">{chaine}</t></si>' for chaine in chaines
    )
    fichiers = {
        "xl/workbook.xml": (
            f'<workbook xmlns="{NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Catalogue" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>"
        ),
        "xl/sharedStrings.xml": f'<sst xmlns="{NS}">{chaines_xml}</sst>',
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{NS}"><sheetData>{"".join(rows_xml)}</sheetData></worksheet>'
        ),
    }
    with zipfile.ZipFile(chemin, "w") as archive:
        for nom, contenu in fichiers.items():
            archive.writestr(nom, contenu)


class CatalogueTest(unittest.TestCase):
    def test_nettoyage(self):
        contenu = (
            "reference;marque;Désignation;compatibilite;prix;stock\n"
            " plaq-001 ;Bosch;Plaquette avant;Model X;12,50;5\n"
            "PLAQ 001;BOSCH;Plaquette avant;Model X;12,50;5\n"
            ";Bosch;Bougie;Model X;4,20;20\n"
            "AMP-003;Bosch;Amortisseur;Model X;abc;3\n"
            "BRA-004;Textar;Disque;Model X;45,00;-2\n"
        )
        with tempfile.TemporaryDirectory() as dossier:
            chemin = Path(dossier) / "entree.csv"
            chemin.write_text(contenu, encoding="utf-8")
            nettoyes, erreurs, statistiques = nettoyer(lire_fichier(chemin))
        self.assertEqual(statistiques["lignes_lues"], 5)
        self.assertEqual(statistiques["lignes_conservees"], 3)
        self.assertEqual(statistiques["doublons_supprimes"], 1)
        self.assertEqual(statistiques["lignes_exclues"], 1)
        self.assertEqual(nettoyes[0]["reference"], "PLAQ-001")
        self.assertEqual(nettoyes[0]["prix"], "12.50")
        types = [erreur["type"] for erreur in erreurs]
        self.assertIn("doublon", types)
        self.assertIn("reference_manquante", types)
        self.assertIn("prix_invalide", types)
        self.assertIn("stock_invalide", types)

    def test_import_xlsx(self):
        lignes = [
            ["reference", "marque", "designation", "compatibilite", "prix", "stock"],
            [" plaq-001 ", "Bosch", "Plaquette avant", "Model X", 12.5, 5],
            ["FIL-002", "Mann", "Filtre à huile", "Model X", 8.9, 12],
        ]
        with tempfile.TemporaryDirectory() as dossier:
            chemin = Path(dossier) / "entree.xlsx"
            ecrire_xlsx(chemin, lignes)
            produits = lire_fichier(chemin)
        nettoyes, erreurs, statistiques = nettoyer(produits)
        self.assertEqual(statistiques["lignes_lues"], 2)
        self.assertEqual(nettoyes[0]["reference"], "PLAQ-001")
        self.assertEqual(nettoyes[0]["prix"], "12.50")
        self.assertEqual(nettoyes[1]["stock"], "12")
        self.assertEqual(erreurs, [])

    def test_comparaison(self):
        precedent = [
            {
                "reference": "A-1",
                "marque": "BOSCH",
                "designation": "Avant",
                "compatibilite": "Model X",
                "prix": "10.00",
                "stock": "2",
            },
            {
                "reference": "OLD-1",
                "marque": "BOSCH",
                "designation": "Ancien",
                "compatibilite": "Model X",
                "prix": "5.00",
                "stock": "1",
            },
        ]
        actuel = [
            {
                "reference": "A-1",
                "marque": "BOSCH",
                "designation": "Avant",
                "compatibilite": "Model X",
                "prix": "11.00",
                "stock": "2",
            },
            {
                "reference": "B-2",
                "marque": "MANN",
                "designation": "Nouveau",
                "compatibilite": "Model X",
                "prix": "8.00",
                "stock": "4",
            },
        ]
        comparaison = comparer(precedent, actuel)
        self.assertEqual(comparaison["resume"], {"nouveaux": 1, "supprimes": 1, "modifies": 1})
        self.assertEqual(comparaison["details"]["modifies"][0]["changements"][0]["champ"], "prix")


if __name__ == "__main__":
    unittest.main()
