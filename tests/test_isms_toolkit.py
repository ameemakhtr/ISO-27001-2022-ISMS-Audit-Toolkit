"""Unit tests for ISO/IEC 27001:2022 catalog, workbook generator, and scorer."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

REPO_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO_ROOT / "scripts"))
import build_isms_workbook  # noqa: E402
import score_audit  # noqa: E402


class TestISMSToolkit(unittest.TestCase):
    def test_catalog_contains_exact_93_unique_controls(self) -> None:
        catalog = json.loads((REPO_ROOT / "data" / "annex_a_controls.json").read_text(encoding="utf-8"))
        self.assertEqual(len(catalog["org_controls"]), 37)
        self.assertEqual(len(catalog["people_controls"]), 8)
        self.assertEqual(len(catalog["physical_controls"]), 14)
        self.assertEqual(len(catalog["tech_controls"]), 34)
        all_ids = [c["id"] for group in catalog.values() for c in group]
        self.assertEqual(len(all_ids), 93)
        self.assertEqual(len(set(all_ids)), 93)

    def test_generated_template_has_all_sheets_formulas_and_scores_zero_compliance(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_xlsx = Path(tmpdir) / "template.xlsx"
            build_isms_workbook.generate_workbook(
                REPO_ROOT / "data" / "annex_a_controls.json", out_xlsx
            )
            wb = load_workbook(out_xlsx, data_only=False)
            self.assertEqual(
                wb.sheetnames,
                [
                    "Executive_Summary",
                    "Asset_Register",
                    "Risk_Register",
                    "Statement_of_Applicability",
                    "A5_Organizational",
                    "A6_People",
                    "A7_Physical",
                    "A8_Technological",
                ],
            )
            # Check Excel formula integrity in Executive Summary & Risk Register
            self.assertTrue(str(wb["Executive_Summary"]["H5"].value).startswith("=IF("))
            self.assertEqual(wb["Risk_Register"]["H3"].value, "=F3*G3")
            self.assertEqual(wb["Statement_of_Applicability"].max_row, 95)

            report = score_audit.score_workbook(out_xlsx)
            self.assertEqual(report.total_controls, 93)
            self.assertEqual(report.overall_compliance_pct, 0.0)
            self.assertEqual(report.total_risks, 4)

    def test_scorer_calculates_partial_and_implemented_compliance_and_rejects_bad_risk(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = Path(tmpdir) / "populated.xlsx"
            build_isms_workbook.generate_workbook(
                REPO_ROOT / "data" / "annex_a_controls.json", xlsx_path
            )
            wb = load_workbook(xlsx_path)
            # Populate all 8 people controls: 4 Implemented, 2 Partial, 2 Not Applicable -> (4 + 1) / 6 = 83.3%
            p_ws = wb["A6_People"]
            for idx, st in enumerate(
                [
                    "Implemented",
                    "Implemented",
                    "Implemented",
                    "Implemented",
                    "Partial",
                    "Partial",
                    "Not Applicable",
                    "Not Applicable",
                ],
                start=3,
            ):
                p_ws.cell(row=idx, column=4, value=st)
            wb.save(xlsx_path)

            report = score_audit.score_workbook(xlsx_path)
            people_dom = next(d for d in report.domains if d.sheet_name == "A6_People")
            self.assertEqual(people_dom.compliance_pct, 83.3)

            # Inject out-of-range likelihood and confirm validation error
            wb["Risk_Register"].cell(row=3, column=6, value=6)
            wb.save(xlsx_path)
            with self.assertRaises(ValueError):
                score_audit.score_workbook(xlsx_path)


if __name__ == "__main__":
    unittest.main()
