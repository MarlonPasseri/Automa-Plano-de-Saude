from __future__ import annotations

import datetime as dt
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
for candidate in (ROOT, ROOT / ".vendor"):
    candidate_str = str(candidate)
    if candidate.exists() and candidate_str not in sys.path:
        sys.path.insert(0, candidate_str)

from plano_saude.matching import PlanLookup
from plano_saude.models import PlanRecord


class PlanLookupTests(unittest.TestCase):
    def test_matches_using_alias(self) -> None:
        competence = dt.date(2025, 1, 1)
        lookup = PlanLookup(
            [
                PlanRecord(
                    provider="BRADESCO",
                    competence=competence,
                    source_pdf="bradesco-25-01.pdf",
                    family_key="1",
                    family_reference="LAILA NOME COMPLETO",
                    beneficiary_name="LAILA NOME COMPLETO",
                    individual_value=150.0,
                    family_value=150.0,
                )
            ],
            aliases={"LAILA": "LAILA NOME COMPLETO"},
        )

        match = lookup.match("Laila", competence)

        self.assertEqual("ok", match.status)
        self.assertEqual(150.0, match.value)
        self.assertEqual("BRADESCO", match.providers)
        self.assertIn("LAILA NOME COMPLETO", match.matched_names)


if __name__ == "__main__":
    unittest.main()
