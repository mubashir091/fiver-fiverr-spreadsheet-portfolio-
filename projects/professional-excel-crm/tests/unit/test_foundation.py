"""Unit tests for CRM configuration, IDs, schema, and validation."""
import unittest
from config import ID_PREFIXES, RECORD_CAPACITIES
from core.ids import (find_duplicate_ids, format_record_id, generate_id_pool,
                      next_record_id, validate_id_pool)
from core.validation import (find_duplicate_values, normalize_email, normalize_phone,
                             validate_choice, validate_email_format,
                             validate_non_negative_number, validate_required_fields)
from schema import ENTITY_DEFINITIONS, get_entity_definition


class TestCRMConfigurationAndSchema(unittest.TestCase):
    def test_all_entities_have_matching_capacity_and_prefix(self):
        self.assertEqual(set(ENTITY_DEFINITIONS), set(ID_PREFIXES))
        self.assertTrue(set(ENTITY_DEFINITIONS).issubset(RECORD_CAPACITIES))
        for key, definition in ENTITY_DEFINITIONS.items():
            self.assertEqual(definition.capacity, RECORD_CAPACITIES[key])
            self.assertEqual(definition.id_prefix, ID_PREFIXES[key])
            self.assertEqual(definition.columns[0], definition.id_header)
            self.assertEqual(len(definition.columns), len(set(definition.columns)))
            self.assertTrue(set(definition.required_fields).issubset(definition.columns))
            self.assertTrue(set(definition.calculated_fields).issubset(definition.columns))
            self.assertTrue(set(definition.system_managed_fields).issubset(definition.columns))
            self.assertTrue(set(definition.multi_user_required_fields).issubset(definition.columns))
            for group in definition.at_least_one_groups:
                self.assertTrue(set(group).issubset(definition.columns))
            for rule in definition.conditional_requirements:
                self.assertIn(rule.when_field, definition.columns)
                self.assertTrue(set(rule.required_fields).issubset(definition.columns))
                self.assertTrue(set(rule.at_least_one_fields).issubset(definition.columns))
                self.assertTrue(set(rule.forbidden_fields).issubset(definition.columns))

    def test_unknown_entity_has_helpful_error(self):
        with self.assertRaisesRegex(KeyError, "Unknown CRM entity"):
            get_entity_definition("companies")

    def test_approved_columns_replace_legacy_headers(self):
        leads = get_entity_definition("leads")
        self.assertIn("First Name", leads.columns)
        self.assertIn("Status", leads.columns)
        self.assertNotIn("Example Required Field", leads.columns)
        self.assertNotIn("Lead Status", leads.columns)
        self.assertEqual(set(leads.required_fields), {"Lead ID", "Date Added", "Last Updated Date"})
        self.assertNotIn("Lead Source", leads.required_fields)
        self.assertNotIn("Priority", leads.required_fields)
        self.assertIn("Activity Details", get_entity_definition("activities").columns)
        self.assertIn("Duration (Minutes)", get_entity_definition("activities").columns)
        self.assertIn("Period Start Date", get_entity_definition("sales_targets").columns)

    def test_task_due_date_is_optional_but_due_time_requires_it(self):
        tasks = get_entity_definition("tasks")
        self.assertIn("Due Date", tasks.columns)
        self.assertNotIn("Due Date", tasks.required_fields)
        self.assertIn("Due Time", tasks.columns)
        self.assertTrue(any(
            rule.when_field == "Due Time" and rule.when_present
            and rule.required_fields == ("Due Date",)
            for rule in tasks.conditional_requirements
        ))

    def test_conditional_identity_requirements_are_explicit(self):
        leads = get_entity_definition("leads")
        customers = get_entity_definition("customers")
        deals = get_entity_definition("deals")
        activities = get_entity_definition("activities")
        tasks = get_entity_definition("tasks")
        self.assertIn(("First Name", "Last Name", "Company"), leads.at_least_one_groups)
        self.assertTrue(any(r.when_field == "Customer Type" and r.when_values == ("Business",)
                            and r.required_fields == ("Company",) for r in customers.conditional_requirements))
        self.assertTrue(any(r.when_field == "Customer Type" and r.when_values == ("Individual",)
                            and r.at_least_one_fields == ("First Name", "Last Name")
                            for r in customers.conditional_requirements))
        self.assertIn(("Lead ID", "Customer ID"), deals.at_least_one_groups)
        self.assertIn(("Lead ID", "Customer ID", "Deal ID"), activities.at_least_one_groups)
        self.assertTrue(any(r.when_field == "Task Type" and r.when_not_values == ("Internal Action",)
                            and r.at_least_one_fields == ("Lead ID", "Customer ID", "Deal ID")
                            for r in tasks.conditional_requirements))
        self.assertEqual(tasks.multi_user_required_fields, ("Assigned To",))

    def test_lead_lost_and_converted_fields_cannot_conflict(self):
        leads = get_entity_definition("leads")
        self.assertTrue(any(
            r.when_field == "Status" and r.when_values == ("Lost",)
            and r.required_fields == ("Lost Reason",)
            and set(r.forbidden_fields) == {"Customer ID", "Conversion Date"}
            for r in leads.conditional_requirements
        ))
        self.assertTrue(any(
            r.when_field == "Status" and r.when_values == ("Converted",)
            and set(r.required_fields) == {"Customer ID", "Conversion Date"}
            and r.forbidden_fields == ("Lost Reason",)
            for r in leads.conditional_requirements
        ))
        self.assertTrue(any(
            r.when_field == "Status" and r.when_not_values == ("Converted",)
            and set(r.forbidden_fields) == {"Customer ID", "Conversion Date"}
            for r in leads.conditional_requirements
        ))

    def test_deal_closure_fields_match_stage(self):
        deals = get_entity_definition("deals")
        open_rule = next(r for r in deals.conditional_requirements
                         if r.when_field == "Deal Stage"
                         and r.when_not_values == ("Closed Won", "Closed Lost"))
        won_rule = next(r for r in deals.conditional_requirements
                        if r.when_field == "Deal Stage" and r.when_values == ("Closed Won",))
        lost_rule = next(r for r in deals.conditional_requirements
                         if r.when_field == "Deal Stage" and r.when_values == ("Closed Lost",))
        self.assertEqual(open_rule.required_fields, ("Expected Close Date",))
        self.assertEqual(set(open_rule.forbidden_fields), {"Actual Close Date", "Lost Reason"})
        self.assertEqual(won_rule.required_fields, ("Actual Close Date",))
        self.assertEqual(won_rule.forbidden_fields, ("Lost Reason",))
        self.assertEqual(set(lost_rule.required_fields), {"Actual Close Date", "Lost Reason"})

    def test_sales_target_optional_won_deals_target(self):
        targets = get_entity_definition("sales_targets")
        self.assertIn("Won Deals Target", targets.columns)
        self.assertNotIn("Won Deals Target", targets.required_fields)


class TestPermanentIDs(unittest.TestCase):
    def test_format_and_generate_pool(self):
        self.assertEqual(format_record_id("lead", 1), "LEAD-0001")
        self.assertEqual(generate_id_pool("CUST", 3), ["CUST-0001", "CUST-0002", "CUST-0003"])

    def test_next_id_uses_highest_existing_number(self):
        self.assertEqual(next_record_id(["LEAD-0001", "LEAD-0008", "CUST-0020"], "LEAD"), "LEAD-0009")

    def test_next_id_does_not_use_row_position(self):
        self.assertEqual(next_record_id(["LEAD-0003", "LEAD-0001", "LEAD-0002"], "LEAD"), "LEAD-0004")

    def test_duplicate_and_pool_validation(self):
        self.assertEqual(find_duplicate_ids(["LEAD-0001", "lead-0001", "LEAD-0002"]), {"LEAD-0001"})
        self.assertEqual(validate_id_pool(["LEAD-0001", "LEAD-0002"], "LEAD", 2), [])
        self.assertTrue(validate_id_pool(["CUST-0001", "CUST-0001"], "LEAD", 2))


class TestRecordValidation(unittest.TestCase):
    def test_required_fields(self):
        issues = validate_required_fields(
            {"Example Required Field": "  ", "Lead Source": "Referral"},
            ("Example Required Field", "Lead Source"),
        )
        self.assertEqual([issue.field for issue in issues], ["Example Required Field"])

    def test_non_negative_numbers(self):
        self.assertEqual(validate_non_negative_number("0", "Deal Value"), [])
        self.assertEqual(validate_non_negative_number("-1", "Deal Value")[0].code, "negative_number")
        self.assertEqual(validate_non_negative_number("abc", "Deal Value")[0].code, "invalid_number")
        self.assertEqual(validate_non_negative_number("2.5", "Won Deals", must_be_integer=True)[0].code, "not_integer")

    def test_choices_and_email(self):
        self.assertEqual(validate_choice("Referral", "Lead Source", ("Referral", "Website")), [])
        self.assertEqual(validate_choice("Other", "Lead Source", ("Referral", "Website"))[0].code, "invalid_choice")
        self.assertEqual(validate_email_format("person@example.com"), [])
        self.assertEqual(validate_email_format("not-an-email")[0].severity, "warning")
        self.assertEqual(validate_email_format(""), [])

    def test_duplicate_normalization(self):
        self.assertEqual(normalize_email("  PERSON@Example.com "), "person@example.com")
        self.assertEqual(normalize_phone("+1 (555) 010-2020"), "+15550102020")
        duplicates = find_duplicate_values([" A ", "a", "", None])
        self.assertEqual(duplicates, {"a"})


if __name__ == "__main__":
    unittest.main()
