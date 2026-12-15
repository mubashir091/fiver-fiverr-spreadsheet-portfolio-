"""Tests for live ID dropdowns across Activities and Follow-ups & Tasks."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.activities_sheet import build_activities_sheet
from workbook.customers_sheet import build_customers_sheet
from workbook.deals_sheet import build_deals_sheet
from workbook.leads_sheet import build_leads_sheet
from workbook.relationships_integration import (
    RELATIONSHIP_LISTS, connect_activity_task_relationships,
)
from workbook.tasks_sheet import build_tasks_sheet


class TestRelationshipDropdownIntegration(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.leads = build_leads_sheet(self.workbook, rows=5)
        self.customers = build_customers_sheet(self.workbook, rows=5)
        self.deals = build_deals_sheet(self.workbook, rows=5)
        self.activities = build_activities_sheet(self.workbook, rows=5)
        self.tasks = build_tasks_sheet(self.workbook, rows=5)

    def connect(self):
        return connect_activity_task_relationships(
            self.workbook,
            leads_result=self.leads,
            customers_result=self.customers,
            deals_result=self.deals,
            activities_result=self.activities,
            tasks_result=self.tasks,
        )

    def test_creates_five_dynamic_source_lists(self):
        result = self.connect()
        self.assertEqual(set(result["defined_names"]), set(RELATIONSHIP_LISTS))
        for name, formula in RELATIONSHIP_LISTS.items():
            self.assertEqual(self.workbook.defined_names[name].attr_text, formula)
            self.assertFalse(self.workbook.defined_names[name].attr_text.startswith("="))
        self.assertEqual(result["relationship_validation_count"], 16)

    def test_activities_register_and_quick_entry_get_four_link_dropdowns(self):
        result = self.connect()
        ws = self.activities["worksheet"]
        first, last = self.activities["first_data_row"], self.activities["last_data_row"]
        quick = self.activities["quick_entry_cells"]
        expected = {
            f"J{first}:J{last}", f"K{first}:K{last}",
            f"L{first}:L{last}", f"M{first}:M{last}",
            quick["Lead ID"], quick["Customer ID"], quick["Deal ID"], quick["Task ID"],
        }
        actual = {
            str(rule.sqref) for rule in ws.data_validations.dataValidation
            if rule.type == "list" and str(rule.formula1) in {"=" + name for name in RELATIONSHIP_LISTS}
        }
        self.assertEqual(actual, expected)
        self.assertEqual(len(result["activity_validation_ranges"]), 8)

    def test_tasks_register_and_quick_entry_get_three_record_links_and_activity_link(self):
        result = self.connect()
        ws = self.tasks["worksheet"]
        first, last = self.tasks["first_data_row"], self.tasks["last_data_row"]
        quick = self.tasks["quick_entry_cells"]
        expected = {
            f"K{first}:K{last}", f"L{first}:L{last}",
            f"M{first}:M{last}", f"N{first}:N{last}",
            quick["Lead ID"], quick["Customer ID"], quick["Deal ID"],
            quick["Completion Activity ID"],
        }
        actual = {
            str(rule.sqref) for rule in ws.data_validations.dataValidation
            if rule.type == "list" and str(rule.formula1).startswith("=")
        }
        self.assertEqual(actual, expected)
        self.assertEqual(len(result["task_validation_ranges"]), 8)

    def test_old_group_rules_are_replaced_without_removing_other_validations(self):
        activity_ws = self.activities["worksheet"]
        task_ws = self.tasks["worksheet"]
        self.connect()
        activity_link_ranges = {
            f"J{self.activities['first_data_row']}:M{self.activities['last_data_row']}",
            *(self.activities["quick_entry_cells"][f] for f in ("Lead ID", "Customer ID", "Deal ID", "Task ID")),
        }
        task_link_ranges = {
            f"K{self.tasks['first_data_row']}:M{self.tasks['last_data_row']}",
            *(self.tasks["quick_entry_cells"][f] for f in ("Lead ID", "Customer ID", "Deal ID")),
        }
        self.assertFalse(any(
            rule.type == "custom" and str(rule.sqref) in activity_link_ranges
            for rule in activity_ws.data_validations.dataValidation
        ))
        self.assertFalse(any(
            rule.type == "custom" and str(rule.sqref) in task_link_ranges
            for rule in task_ws.data_validations.dataValidation
        ))
        self.assertTrue(any(rule.type == "date" for rule in activity_ws.data_validations.dataValidation))
        self.assertTrue(any(rule.type == "date" for rule in task_ws.data_validations.dataValidation))
        self.assertTrue(any(rule.type == "custom" and "OR(" in rule.formula1
                            for rule in task_ws.data_validations.dataValidation))

    def test_missing_source_table_fails_closed(self):
        wrong = dict(self.leads)
        wrong["table_name"] = "tblOther"
        with self.assertRaisesRegex(ValueError, "tblLeads"):
            connect_activity_task_relationships(
                self.workbook, leads_result=wrong, customers_result=self.customers,
                deals_result=self.deals, activities_result=self.activities,
                tasks_result=self.tasks,
            )

    def test_save_reload_preserves_relationship_names_and_dropdowns(self):
        self.connect()
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        self.assertEqual(loaded.defined_names["LeadIDOptions"].attr_text, RELATIONSHIP_LISTS["LeadIDOptions"])
        activity_rules = loaded["Activities"].data_validations.dataValidation
        task_rules = loaded["Follow-ups & Tasks"].data_validations.dataValidation
        self.assertTrue(any(v.formula1 == "=TaskIDOptions" and str(v.sqref) == "M21:M25" for v in activity_rules))
        self.assertTrue(any(v.formula1 == "=ActivityIDOptions" and str(v.sqref) == "N21:N25" for v in task_rules))


if __name__ == "__main__":
    unittest.main()
