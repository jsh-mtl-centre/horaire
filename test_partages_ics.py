"""Partages dans les calendriers des familles et les statistiques."""
import unittest
from datetime import date

import generate_ics as ics
import generate_stats as stats


def row(team, **changes):
    return dict(dict(Date="2026-12-18", Arena="MONT-ROYAL", Heure_debut="17:00", Heure_fin="18:00",
                     Affectation=team, Commentaire="", No_match="", Demi_glace="FALSE"), **changes)


def description(r):
    event = ics.create_ics_event(r, {"MONT-ROYAL": "Montréal"})
    return next(line for line in event.splitlines() if line.startswith("DESCRIPTION:"))


class PartagesTests(unittest.TestCase):
    def test_mont_royal(self):
        rows = [row("M11-A-PHENIX"), row("M11-A-FAUCONS", Demi_glace="TRUE")]
        one, two = ics.count_ice_shares(rows)
        self.assertIn("Pratique (demi-glace avec M11-A-FAUCONS)", description(one))
        self.assertIn("avec M11-A-PHENIX", description(two))
        self.assertNotIn("_partage", rows[0])
        self.assertTrue(ics.is_half_ice({"Glace partagée": "TRUE"}))

    def test_hockey_libre(self):
        rows = [row(f"M9-C-{i}", Commentaire="Hockey libre") for i in range(7)]
        events = ics.count_ice_shares(rows)
        self.assertIn("Hockey libre (avec M9-C-1", description(events[0]))
        self.assertNotIn("M9-C-0", description(events[0]))
        self.assertEqual(len(ics.merge_shared_activities(events)), 1)
        day = date(2026, 12, 18)
        self.assertEqual([a["parts"] for a in stats.activities(rows, day, day)], [7] * 7)
        self.assertEqual(description(ics.count_ice_shares(rows[:1])[0]), "DESCRIPTION:Hockey libre")
        practices = [dict(r, Commentaire="") for r in rows[:3]]
        self.assertIn("glace partagée avec", description(ics.count_ice_shares(practices)[0]))

    def test_pas_de_partenaire_deduit(self):
        for change in [dict(No_match="44"), dict(Heure_debut="17:30"), dict(Arena="ST-LOUIS"),
                       dict(Commentaire="vs Jets"), dict(Affectation="M11-AA")]:
            pair = [row("M11-AA"), row("M11-BB", **change)]
            self.assertEqual(description(ics.count_ice_shares(pair)[0]), "DESCRIPTION:Pratique")
