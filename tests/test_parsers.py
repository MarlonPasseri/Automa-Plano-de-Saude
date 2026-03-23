from __future__ import annotations

import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
for candidate in (ROOT, ROOT / ".vendor"):
    candidate_str = str(candidate)
    if candidate.exists() and candidate_str not in sys.path:
        sys.path.insert(0, candidate_str)

from plano_saude.parsers import parse_sulamerica


class ParseSulAmericaTests(unittest.TestCase):
    def test_flushes_last_family_when_total_line_is_missing(self) -> None:
        pages = [
            "\n".join(
                [
                    "RELACAO DE SEGURADOS ATIVOS",
                    "1 12345- MARIA SILVA 123.456.789-00 1001 01/01/1980 45 TITULAR 01/01/2020 R$ 120,00",
                    "2 12345- JOAO SILVA 123.456.789-01 1001 01/01/2010 15 FILHO 01/01/2020 R$ 80,00",
                ]
            )
        ]

        outcome = parse_sulamerica(Path("81H0J - 25-01.pdf"), pages)

        self.assertEqual(2, len(outcome.records))
        self.assertEqual(200.0, outcome.records[0].family_value)
        self.assertEqual(1, len(outcome.warnings))
        self.assertIn("fim do arquivo", outcome.warnings[0])

    def test_flushes_previous_family_before_new_group_without_total(self) -> None:
        pages = [
            "\n".join(
                [
                    "RELACAO DE SEGURADOS ATIVOS",
                    "1 12345- MARIA SILVA 123.456.789-00 1001 01/01/1980 45 TITULAR 01/01/2020 R$ 120,00",
                    "2 12345- JOAO SILVA 123.456.789-01 1001 01/01/2010 15 FILHO 01/01/2020 R$ 80,00",
                    "3 12345- ANA COSTA 123.456.789-02 2002 01/01/1985 40 TITULAR 01/01/2020 R$ 150,00",
                    "Total da Familia: R$ 150,00",
                ]
            )
        ]

        outcome = parse_sulamerica(Path("81H0J - 25-01.pdf"), pages)
        family_totals = {(record.family_key, record.family_value) for record in outcome.records}

        self.assertIn(("1001", 200.0), family_totals)
        self.assertIn(("2002", 150.0), family_totals)
        self.assertEqual(1, len(outcome.warnings))
        self.assertIn("antes do proximo grupo", outcome.warnings[0])


if __name__ == "__main__":
    unittest.main()
