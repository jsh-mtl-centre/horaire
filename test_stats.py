import json
import unittest

from generate_stats import snapshot, split, rink_addresses


class StatsTests(unittest.TestCase):
    def test_publication(self):
        row = dict(Date="2026-12-01", Arena="ST-LOUIS", Heure_debut="17:00", Heure_fin="18:00",
                   Affectation="M11-A", Commentaire="texte libre", Note_privee="confidentiel", No_match="")
        rows = [row, dict(row, Note_privee="PROPOSITION"),
                dict(row, Heure_debut="18:00", Heure_fin="19:00", Commentaire="Power Skating"),
                dict(row, Heure_debut="19:00", Heure_fin="20:00", Commentaire="vs Jets",
                     No_match="42", Tournoi="TRUE")]
        data = snapshot(rows, ["M11-A"], {})
        self.assertEqual([e[5] for e in data["events"]], ["Pratique", "Tournoi"])
        self.assertEqual(data["ice"][0][2:], [0, 60, 60, 0, 0, 0, 0, 60])
        for value in ("Note_privee", "confidentiel", "texte libre", "PROPOSITION"):
            self.assertNotIn(value, json.dumps(data))

    def test_same_address(self):
        addresses = {"A": "3440 Rue Jarry E, Montréal", "B": "3440 rue Jarry Est, Montreal",
                     "C": "3440 Rue Jarry O, Montréal"}
        sites = rink_addresses(["A", "B", "C", "D"], addresses)
        self.assertEqual(sites["A"], sites["B"])
        self.assertNotEqual(sites["A"], sites["C"])
        self.assertNotIn("D", sites)

    def test_shared_ice(self):
        totals = split([("equipe", (0, 60)), ("powerskating", (30, 60)), ("libre", (0, 90))])
        self.assertEqual(totals, [0, 0, 45, 0, 30, 0, 0, 15])
