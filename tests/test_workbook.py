from __future__ import annotations

import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
for candidate in (ROOT, ROOT / ".vendor"):
    candidate_str = str(candidate)
    if candidate.exists() and candidate_str not in sys.path:
        sys.path.insert(0, candidate_str)

from openpyxl import Workbook, load_workbook

from plano_saude.matching import PlanLookup
from plano_saude.models import PlanRecord
from plano_saude.workbook import update_template_workbook


class WorkbookUpdateTests(unittest.TestCase):
    def test_updates_template_and_adds_audit_sheets(self) -> None:
        competence = dt.date(2025, 1, 1)
        records = [
            PlanRecord(
                provider="BRADESCO",
                competence=competence,
                source_pdf="bradesco-25-01.pdf",
                family_key="10",
                family_reference="MARIA SILVA",
                beneficiary_name="MARIA SILVA",
                individual_value=200.0,
                family_value=200.0,
            )
        ]
        lookup = PlanLookup(records)

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)
            template_path = tmp_path / "modelo.xlsx"
            output_path = tmp_path / "saida.xlsx"

            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Rateio"
            worksheet.append(
                [
                    "ID",
                    "ID COLABORADOR",
                    "NOME COLABORADOR",
                    "MES",
                    "HORAS MES",
                    "GP",
                    "HORAS TRABALHADAS",
                    "PROPORCAO DE HORA",
                    "VALOR PLANO",
                    "VALOR FINAL",
                ]
            )
            worksheet.append([1, 1, "MARIA", competence, 220, "A", 110, 0.5, None, None])
            workbook.save(template_path)

            updated_rows, target_rows = update_template_workbook(
                template_path=template_path,
                output_path=output_path,
                lookup=lookup,
                extracted_records=records,
            )

            result_workbook = load_workbook(output_path)
            result_sheet = result_workbook["Rateio"]

            self.assertEqual(1, updated_rows)
            self.assertEqual(1, target_rows)
            self.assertEqual(200.0, result_sheet["I2"].value)
            self.assertEqual('=IF(AND(ISNUMBER(I2),ISNUMBER(H2)),I2*H2,"")', result_sheet["J2"].value)
            self.assertIn("ValoresPlanos", result_workbook.sheetnames)
            self.assertIn("FamiliasPlanos", result_workbook.sheetnames)
            self.assertIn("ConferenciaPlanos", result_workbook.sheetnames)


if __name__ == "__main__":
    unittest.main()
