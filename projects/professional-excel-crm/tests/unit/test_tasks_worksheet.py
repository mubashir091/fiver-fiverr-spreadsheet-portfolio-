"""Tests for the Follow-ups & Tasks worksheet scaffold."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.tasks_sheet import (
    HEADERS, INPUT_COLUMNS, REQUIRED_COLUMNS, SYSTEM_COLUMNS,
    TASK_TYPES, TASK_STATUSES, PRIORITIES, build_tasks_sheet,
)


class TestTasksWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.result = build_tasks_sheet(self.workbook, rows=12)
        self.ws = self.result["worksheet"]

    def test_exact_approved_register_and_table(self):
        self.assertEqual(self.ws.max_column, 18)
        self.assertEqual(
            [self.ws.cell(self.result["header_row"], col).value for col in range(1, 19)],
            list(HEADERS),
        )
        self.assertEqual(self.result["header_row"], 20)
        self.assertEqual(self.result["first_data_row"], 21)
        self.assertEqual(self.result["last_data_row"], 32)
        self.assertEqual(list(self.ws.tables.keys()), ["tblTasks"])
        self.assertEqual(self.ws.tables["tblTasks"].ref, "A20:R32")
        self.assertEqual(self.ws.freeze_panes, "A21")

    def test_quick_entry_panel_has_relationship_and_completion_fields(self):
        quick = self.result["quick_entry_cells"]
        self.assertEqual(self.ws["A1"].value, "FOLLOW-UPS & TASKS")
        self.assertEqual(self.ws["A4"].value, "QUICK TASK ENTRY")
        for field in (
            "Task Title", "Task Type", "Task Status", "Priority", "Due Date",
            "Due Time", "Assigned To", "Lead ID", "Customer ID", "Deal ID",
            "Completion Activity ID", "Completion Notes", "Reminder Date",
            "Task Details", "Created Date",
        ):
            self.assertIn(field, quick)
        self.assertFalse(self.ws[quick["Task Title"]].protection.locked)
        self.assertTrue(self.ws[quick["Created Date"]].protection.locked)
        self.assertEqual(quick["Lead ID"], "G10")
        self.assertEqual(quick["Customer ID"], "M10")
        self.assertEqual(quick["Deal ID"], "A12")
        self.assertEqual(quick["Task Type"], "G6")

    def test_editable_and_system_managed_columns_are_correct(self):
        self.assertEqual(self.result["input_columns"], INPUT_COLUMNS)
        self.assertEqual(self.result["required_columns"], REQUIRED_COLUMNS)
        self.assertEqual(self.result["system_columns"], SYSTEM_COLUMNS)
        first = self.result["first_data_row"]
        indexes = {name: col + 1 for col, name in enumerate(HEADERS)}
        for name in INPUT_COLUMNS:
            self.assertFalse(self.ws.cell(first, indexes[name]).protection.locked, name)
        for name in SYSTEM_COLUMNS:
            self.assertTrue(self.ws.cell(first, indexes[name]).protection.locked, name)
        self.assertFalse(self.ws.protection.sheet)
        self.assertFalse(self.ws.protection.autoFilter)
        self.assertFalse(self.ws.protection.sort)

    def test_required_dropdowns_and_due_date_validations(self):
        observed = {(rule.type, str(rule.sqref)): rule for rule in self.ws.data_validations.dataValidation}
        first, last = self.result["first_data_row"], self.result["last_data_row"]
        self.assertEqual(observed[("list", f"D{first}:D{last}")].formula1, '"' + ",".join(TASK_TYPES) + '"')
        self.assertEqual(observed[("list", f"E{first}:E{last}")].formula1, '"' + ",".join(TASK_STATUSES) + '"')
        self.assertEqual(observed[("list", f"F{first}:F{last}")].formula1, '"' + ",".join(PRIORITIES) + '"')
        for col in ("G", "H", "O", "Q", "R"):
            self.assertIn(("date", f"{col}{first}:{col}{last}"), observed)
        self.assertIn(("time", f"I{first}:I{last}"), observed)
        due_time_rule = observed[("custom", f"I{first}:I{last}")]
        self.assertIn("$H21<>", due_time_rule.formula1)
        self.assertIn("$I21=", due_time_rule.formula1)

    def test_normal_tasks_need_a_crm_link_but_internal_action_can_be_unlinked(self):
        first, last = self.result["first_data_row"], self.result["last_data_row"]
        rule = next(
            item for item in self.ws.data_validations.dataValidation
            if item.type == "custom" and str(item.sqref) == f"K{first}:M{last}"
        )
        self.assertIn('$D21="Internal Action"', rule.formula1)
        for col in ("K", "L", "M"):
            self.assertIn("$" + col + '21<>""', rule.formula1)
        self.assertIn("Internal Action may be unlinked", rule.error)

    def test_quick_entry_relationship_rule_covers_all_three_links(self):
        quick = self.result["quick_entry_cells"]
        expected = {quick[field] for field in ("Lead ID", "Customer ID", "Deal ID")}
        rules = {
            str(item.sqref): item for item in self.ws.data_validations.dataValidation
            if item.type == "custom" and str(item.sqref) in expected
        }
        self.assertEqual(set(rules), expected)
        formula = next(iter(rules.values())).formula1
        self.assertIn(f'{quick["Task Type"]}="Internal Action"', formula)
        for field in ("Lead ID", "Customer ID", "Deal ID"):
            self.assertIn(quick[field], formula.replace("$", ""))
        self.assertTrue(all(rule.formula1 == formula for rule in rules.values()))

    def test_task_and_activity_meanings_are_not_mixed(self):
        self.assertIn("Activities record what happened", self.ws["A2"].value)
        self.assertIn("does not", self.ws[self.result["note_row"]][0].value.lower())
        self.assertIn("does not allocate Task IDs", self.ws[self.result["note_row"]][0].value)

    def test_print_layout_and_conditional_formatting(self):
        duplicate_rules = [rule for rule in self.ws.data_validations.dataValidation if rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")]
        self.assertEqual(len(duplicate_rules), 1)
        self.assertTrue(any("COUNTIF" in rule.formula[0] for rules in self.ws.conditional_formatting._cf_rules.values() for rule in rules))
        self.assertEqual(self.ws.page_setup.orientation, "landscape")
        self.assertEqual(int(self.ws.page_setup.paperSize), 66)
        self.assertEqual(self.ws.page_setup.fitToWidth, 1)
        self.assertEqual(self.ws.page_setup.fitToHeight, 0)
        self.assertEqual(self.ws.print_title_rows, "$16:$20")
        self.assertEqual(self.ws.print_area, "'Follow-ups & Tasks'!$A$1:$R$" + str(self.result["note_row"]))
        self.assertGreaterEqual(len(self.ws.conditional_formatting), 4)

    def test_save_reload_preserves_task_table_validations_and_protection(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        ws = loaded["Follow-ups & Tasks"]
        self.assertEqual(ws.tables["tblTasks"].ref, "A20:R32")
        self.assertEqual(len(ws.data_validations.dataValidation), 22)
        self.assertFalse(ws.protection.sheet)
        self.assertEqual(ws.freeze_panes, "A21")
        self.assertEqual(ws["K21"].number_format, "@")
        self.assertEqual(ws["H21"].number_format, "dd-mmm-yyyy")
        self.assertEqual(ws["I21"].number_format, "hh:mm")

    def test_duplicate_sheet_and_invalid_row_count_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_tasks_sheet(self.workbook)
        with self.assertRaisesRegex(ValueError, "rows must be at least 1"):
            build_tasks_sheet(Workbook(), rows=0)


if __name__ == "__main__":
    unittest.main()
