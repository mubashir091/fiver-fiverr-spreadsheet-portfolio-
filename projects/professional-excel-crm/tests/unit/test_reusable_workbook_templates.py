"""Tests for the structured reusable workbook template families."""
import importlib.util
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from template.workbook_templates import (
    build_data_entry_template,
    build_form_template,
    build_report_template,
)


class TestReusableWorkbookTemplates(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()

    def test_data_entry_template_marks_inputs_formulas_and_required_fields(self):
        ws = self.workbook.active
        ws.title = "Leads"
        result = build_data_entry_template(
            ws,
            "LEAD REGISTER",
            "Manage incoming business leads",
            ["Lead ID", "Lead Name", "Source", "Age (Days)"],
            rows=12,
            input_columns=["Lead Name", "Source"],
            formula_columns=["Age (Days)"],
            required_columns=["Lead Name", "Source"],
            table_name="tblLeadRegister",
        )
        self.assertEqual(result["header_row"], 5)
        self.assertEqual(result["last_data_row"], 17)
        self.assertEqual(ws.freeze_panes, "A6")
        self.assertEqual(ws["B6"].fill.fgColor.rgb[-6:], "FFF8E7")
        self.assertEqual(ws["D6"].fill.fgColor.rgb[-6:], "EEF2FF")
        self.assertEqual(ws["B5"].comment.text, "Required field. Complete this value for each record.")
        self.assertIn("tblLeadRegister", ws.tables)
        self.assertEqual(ws.tables["tblLeadRegister"].ref, "A5:D17")
        self.assertEqual(ws.page_setup.orientation, "landscape")

    def test_data_entry_template_supports_a_separate_top_panel(self):
        ws = self.workbook.active
        ws.title = "Leads"
        result = build_data_entry_template(
            ws, "LEAD REGISTER", "Register subtitle",
            ["Lead ID", "Company", "Status"], rows=5,
            input_columns=["Company", "Status"], formula_columns=["Lead ID"],
            table_name="tblLeadRegister", start_row=9,
        )
        self.assertEqual(result["header_row"], 13)
        self.assertEqual(result["first_data_row"], 14)
        self.assertEqual(result["last_data_row"], 18)
        self.assertEqual(ws.freeze_panes, "A14")
        self.assertEqual(ws["A9"].value, "LEAD REGISTER")
        self.assertEqual(ws["A11"].value, "Enter records in the highlighted cells. Calculated columns are shaded blue.")
        self.assertEqual(ws.tables["tblLeadRegister"].ref, "A13:C18")
        self.assertEqual(ws.print_area, "'Leads'!$A$9:$C$18")

    def test_data_entry_rejects_invalid_start_row(self):
        ws = self.workbook.active
        with self.assertRaisesRegex(ValueError, "start_row must be a positive integer"):
            build_data_entry_template(ws, "TITLE", "Subtitle", ["Name"], start_row=0)

    def test_data_entry_rejects_overlapping_or_unknown_columns(self):
        ws = self.workbook.active
        with self.assertRaisesRegex(ValueError, "both editable and calculated"):
            build_data_entry_template(
                ws, "TITLE", "Subtitle", ["Name", "Total"],
                input_columns=["Name", "Total"], formula_columns=["Total"],
            )
        with self.assertRaisesRegex(ValueError, "Unknown column"):
            build_data_entry_template(
                ws, "TITLE", "Subtitle", ["Name"], input_columns=["Missing"],
            )

    def test_report_template_builds_summary_cards_and_structured_tables(self):
        ws = self.workbook.active
        ws.title = "Reports"
        result = build_report_template(
            ws,
            "SALES PERFORMANCE REPORT",
            "Monthly business review",
            8,
            [
                {"label": "Revenue", "value": "=SUM(B15:B19)", "number_format": "$#,##0"},
                {"label": "Orders", "value": "=COUNTA(A15:A19)"},
                {"label": "Average Order", "value": "=AVERAGE(B15:B19)", "number_format": "$#,##0.00"},
                {"label": "Growth", "value": "=0.12", "number_format": "0.0%"},
            ],
            [
                {"title": "Sales Detail", "description": "Transaction-level summary.",
                 "headers": ["Month", "Revenue", "Orders"], "table_name": "tblSalesReport", "rows": 5},
                "Management Notes",
            ],
        )
        self.assertEqual(len(result["summary_cards"]), 4)
        self.assertEqual(ws["A7"].value, "=SUM(B15:B19)")
        self.assertEqual(ws["A10"].value, "Sales Detail")
        self.assertIn("tblSalesReport", ws.tables)
        self.assertEqual(result["table_ranges"]["Sales Detail"], (12, 13, 17, 3))
        self.assertEqual(ws.page_setup.orientation, "landscape")
        self.assertEqual(ws.sheet_view.showGridLines, False)

    def test_form_template_groups_fields_and_adds_real_validations(self):
        ws = self.workbook.active
        ws.title = "New Lead Form"
        result = build_form_template(
            ws,
            "NEW LEAD INTAKE",
            "Capture the minimum information needed for follow-up",
            [
                {"label": "Lead Name", "required": True, "group": "CONTACT DETAILS",
                 "help": "Use the person's or organization's preferred name."},
                {"label": "Email", "type": "text"},
                {"label": "Source", "options": ["Website", "Referral", "Event"]},
                {"label": "Expected Value", "type": "decimal"},
                {"label": "Next Follow-up", "type": "date"},
            ],
        )
        self.assertIn("Lead Name", result["field_rows"])
        self.assertEqual(ws.cell(result["field_rows"]["Lead Name"], 1).value, "Lead Name *")
        self.assertEqual(result["validations"]["Email"], "textLength")
        self.assertEqual(result["validations"]["Source"], "list")
        self.assertEqual(result["validations"]["Expected Value"], "decimal")
        self.assertEqual(result["validations"]["Next Follow-up"], "date")
        self.assertEqual(len(ws.data_validations.dataValidation), 4)
        self.assertFalse(ws.cell(result["field_rows"]["Lead Name"], 2).protection.locked)
        self.assertEqual(ws.page_setup.orientation, "portrait")

    def test_form_rejects_duplicate_labels_and_invalid_dropdowns(self):
        ws = self.workbook.active
        with self.assertRaisesRegex(ValueError, "unique"):
            build_form_template(ws, "TITLE", "Subtitle", ["Name", "Name"])
        with self.assertRaisesRegex(ValueError, "unique"):
            build_form_template(
                ws, "TITLE", "Subtitle",
                [{"label": "Source", "options": ["Website", "Website"]}],
            )


    def test_review_generator_reports_all_six_sample_leads(self):
        project_root = Path(__file__).resolve().parents[2]
        script = project_root / "scripts" / "generate_template_family_review.py"
        spec = importlib.util.spec_from_file_location("review_generator", script)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)

        with tempfile.TemporaryDirectory() as directory:
            module.TARGET = Path(directory) / "review.xlsx"
            module.build_review_workbook()
            generated = load_workbook(module.TARGET, data_only=False)

        data_entry = generated["Data Entry"]
        report = generated["Report"]
        form = generated["Form"]
        self.assertEqual([data_entry.cell(r, 1).value for r in range(6, 12)],
                         [f"LD-{1000 + n}" for n in range(1, 7)])
        self.assertEqual(report.tables["tblReviewReport"].ref, "A12:F18")
        self.assertEqual([report.cell(r, 1).value for r in range(13, 19)],
                         [f"LD-{1000 + n}" for n in range(1, 7)])
        self.assertEqual(report["A7"].value, "=COUNTA(A13:A18)")
        self.assertEqual(report["C7"].value, '=COUNTIF(C13:C18,"Qualified")')
        self.assertEqual(report["E7"].value, "=SUM(F13:F18)")
        self.assertEqual(report["G7"].value, "=AVERAGE(F13:F18)")
        self.assertIn("A5:H5", {str(rng) for rng in report.merged_cells.ranges})
        self.assertFalse(report["A5"].alignment.wrap_text)
        self.assertIsNone(form["B16"].value)

    def test_generated_templates_survive_save_and_reload(self):
        ws = self.workbook.active
        ws.title = "Leads"
        build_data_entry_template(
            ws, "LEADS", "Register", ["Lead ID", "Name", "Status"],
            rows=4, input_columns=["Name", "Status"], formula_columns=["Lead ID"],
            table_name="tblLeads",
        )
        ws["A6"] = "=ROW()-5"
        ws["B6"] = "Sample"
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "template-review.xlsx"
            self.workbook.save(path)
            loaded = load_workbook(path)
        loaded_ws = loaded["Leads"]
        self.assertEqual(loaded_ws["A6"].value, "=ROW()-5")
        self.assertEqual(loaded_ws["B6"].value, "Sample")
        self.assertIn("tblLeads", loaded_ws.tables)
        self.assertEqual(loaded_ws.freeze_panes, "A6")


if __name__ == "__main__":
    unittest.main()
