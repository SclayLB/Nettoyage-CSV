import tempfile
import unittest
from pathlib import Path

from catalogue import comparer, lire_fichier, nettoyer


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
