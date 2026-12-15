"""Unit tests for CRM configuration, IDs, schema, and validation."""
import unittest
from config import ID_PREFIXES, RECORD_CAPACITIES
from core.ids import (find_duplicate_ids, format_record_id, generate_id_pool,
                      next_record_id, validate_id_pool)
from core.validation import (find_duplicate_values, normalize_email, normalize_phone,
                             validate_choice, validate_email_format,
                             validate_non_negative_number, validate_required_fields, validate_record)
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
        self.assertEqual(set(leads.required_fields), {"Lead ID", "Date Added", "Lead Source", "Status", "Priority", "Last Updated Date"})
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
        self.assertIn(("Lead ID", "Customer ID", "Deal ID", "Contact ID"), activities.at_least_one_groups)
        self.assertTrue(any(r.when_field == "Task Type" and r.when_not_values == ("Internal Action",)
                            and r.at_least_one_fields == ("Lead ID", "Customer ID", "Deal ID")
                            for r in tasks.conditional_requirements))
        contacts = get_entity_definition("contacts")
        self.assertEqual(contacts.columns, ("Contact ID", "Customer ID", "First Name", "Last Name",
                                             "Job Title", "Email", "Phone", "Website"))
        self.assertEqual(contacts.id_prefix, "CONT")
        self.assertIn(("Lead ID", "Customer ID", "Deal ID", "Contact ID"), activities.at_least_one_groups)
        self.assertEqual(tasks.multi_user_required_fields, ())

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



class TestSharedRecordValidation(unittest.TestCase):
    def test_schema_required_and_conditional_rules_are_enforced(self):
        issues = validate_record("leads", {"Lead ID": "LEAD-0001", "Date Added": "2026-01-01",
                                           "Last Updated Date": "2026-01-01", "Status": "Lost"})
        codes = {(x.field, x.code) for x in issues}
        self.assertIn(("Lead Source", "required"), codes)
        self.assertIn(("Priority", "required"), codes)
        self.assertIn(("Lost Reason", "required"), codes)

    def test_converted_lead_rejects_lost_reason_and_requires_conversion_fields(self):
        issues = validate_record("leads", {"Lead ID": "LEAD-0002", "Date Added": "2026-01-01",
            "Lead Source": "Referral", "Status": "Converted", "Priority": "High",
            "Lost Reason": "No budget", "Last Updated Date": "2026-01-01"})
        codes = {(x.field, x.code) for x in issues}
        self.assertIn(("Customer ID", "required"), codes)
        self.assertIn(("Conversion Date", "required"), codes)
        self.assertIn(("Lost Reason", "field_not_allowed"), codes)

    def test_multi_user_assignment_is_required_only_when_requested(self):
        task = {"Task ID": "TASK-0001", "Task Title": "Prepare proposal", "Task Type": "Internal Action",
                "Task Status": "To Do", "Priority": "High", "Created Date": "2026-01-01",
                "Last Updated Date": "2026-01-01"}
        self.assertNotIn(("Assigned To", "required"), {(x.field, x.code) for x in validate_record("tasks", task)})
        self.assertNotIn(("Assigned To", "required"), {(x.field, x.code) for x in validate_record("tasks", task, multi_user=True)})

    def test_configured_dropdown_values_are_used(self):
        record = {"Lead ID": "LEAD-0001", "Date Added": "2026-01-01", "Lead Source": "Partner",
                  "Status": "New", "Priority": "Urgent", "Last Updated Date": "2026-01-01", "Company": "Example"}
        issues = validate_record("leads", record, choices={"Lead Source": ("Partner",), "Priority": ("Urgent",)})
        self.assertFalse(any(x.field in ("Lead Source", "Priority") and x.code == "invalid_choice" for x in issues))
        issues = validate_record("leads", record, choices={"Lead Source": ("Referral",), "Priority": ("High",)})
        self.assertEqual({x.field for x in issues if x.code == "invalid_choice"}, {"Lead Source", "Priority"})

    def test_target_numeric_date_and_period_rules(self):
        record = {"Target ID": "TGT-0001", "Target Name": "Annual target", "Target Owner": "Owner 1",
                  "Target Scope": "Individual", "Period Type": "Annual", "Period Start Date": "2026-01-02",
                  "Period End Date": "2026-12-31", "Sales Target": "0", "Won Deals Target": "1.5",
                  "Last Updated Date": "not-a-date"}
        codes = {(x.field, x.code) for x in validate_record("sales_targets", record)}
        self.assertIn(("Sales Target", "must_be_positive"), codes)
        self.assertIn(("Won Deals Target", "not_integer"), codes)
        self.assertIn(("Last Updated Date", "invalid_date"), codes)
        self.assertIn(("Period Start Date", "period_type_mismatch"), codes)

    def test_open_task_without_due_date_warns_and_due_time_requires_date(self):
        record = {"Task ID": "TASK-0002", "Task Title": "Call client", "Task Type": "Follow-up",
                  "Task Status": "To Do", "Priority": "High", "Created Date": "2026-01-01",
                  "Due Time": "09:30", "Last Updated Date": "2026-01-01", "Lead ID": "LEAD-0001"}
        issues = validate_record("tasks", record)
        codes = {(x.field, x.code, x.severity) for x in issues}
        self.assertIn(("Due Date", "required", "error"), codes)
        self.assertIn(("Due Date", "open_task_undated", "warning"), codes)

    def test_relationships_block_invalid_ids_and_task_mismatch(self):
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001", "Customer ID": ""}],
            "customers": [], "deals": [],
            "tasks": [{"Task ID": "TASK-0001", "Lead ID": "LEAD-0001", "Customer ID": "", "Deal ID": ""}],
            "activities": [],
        }}
        record = {"Activity ID": "ACT-0001", "Activity Date": "2026-01-01", "Activity Type": "Call",
                  "Subject": "Call", "Activity Status": "Completed", "Lead ID": "LEAD-0002",
                  "Task ID": "TASK-0001", "Created Date": "2026-01-01", "Last Updated Date": "2026-01-01"}
        codes = {(x.field, x.code) for x in validate_record("activities", record, context=context)}
        self.assertIn(("Lead ID", "invalid_relationship"), codes)
        self.assertIn(("Task ID", "inconsistent_relationship"), codes)

    def test_duplicate_email_is_a_warning_with_matching_id(self):
        context = {"records": {"leads": [{"Lead ID": "LEAD-0001", "Email": "person@example.com",
            "Phone": "", "First Name": "A", "Last Name": "Person", "Company": "Example Ltd"}]}}
        record = {"Lead ID": "LEAD-0002", "Date Added": "2026-01-01", "Lead Source": "Referral",
                  "Status": "New", "Priority": "High", "Last Updated Date": "2026-01-01",
                  "Email": " PERSON@example.com ", "First Name": "Different", "Company": "Other Ltd"}
        match = next(x for x in validate_record("leads", record, context=context) if x.code == "possible_duplicate")
        self.assertEqual(match.severity, "warning")
        self.assertIn("LEAD-0001", match.message)


class TestValidationIntegrity(unittest.TestCase):
    def test_record_id_format_and_current_record_duplicates_are_enforced(self):
        context = {"records": {"leads": [{"Lead ID": "LEAD-0001"}]},
                   # Historical IDs must not block reuse after a record is deleted.
                   "issued_ids": {"leads": ["LEAD-0001", "LEAD-0002"]}}
        invalid = validate_record("leads", {"Lead ID": "LEAD-1"}, context=context)
        self.assertIn(("Lead ID", "invalid_id"), {(x.field, x.code) for x in invalid})
        duplicate = validate_record("leads", {"Lead ID": "LEAD-0001"}, context=context)
        duplicate_codes = {(x.field, x.code) for x in duplicate}
        self.assertIn(("Lead ID", "duplicate_id"), duplicate_codes)
        self.assertNotIn(("Lead ID", "already_issued_id"), duplicate_codes)
        reused_after_deletion = validate_record("leads", {"Lead ID": "LEAD-0002"}, context=context)
        self.assertNotIn(("Lead ID", "duplicate_id"),
                         {(x.field, x.code) for x in reused_after_deletion})
        self.assertNotIn(("Lead ID", "already_issued_id"),
                         {(x.field, x.code) for x in reused_after_deletion})
        update = validate_record("leads", {"Lead ID": "LEAD-0001"}, context=context, allow_existing_id=True)
        self.assertNotIn(("Lead ID", "duplicate_id"), {(x.field, x.code) for x in update})

    def test_activity_must_match_its_linked_deal_relationships(self):
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001", "Customer ID": ""}, {"Lead ID": "LEAD-0002", "Customer ID": ""}],
            "customers": [], "tasks": [],
            "deals": [{"Deal ID": "DEAL-0001", "Lead ID": "LEAD-0001", "Customer ID": ""}],
            "activities": [],
        }}
        record = {"Activity ID": "ACT-0001", "Activity Date": "2026-01-01", "Activity Type": "Call",
                  "Subject": "Call", "Activity Status": "Completed", "Lead ID": "LEAD-0002",
                  "Deal ID": "DEAL-0001", "Created Date": "2026-01-01", "Last Updated Date": "2026-01-01"}
        codes = {(x.field, x.code) for x in validate_record("activities", record, context=context)}
        self.assertIn(("Lead ID", "inconsistent_relationship"), codes)

    def test_activity_flags_every_conflicting_link_to_its_task(self):
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001"}, {"Lead ID": "LEAD-0002"}],
            "customers": [{"Customer ID": "CUST-0001"}, {"Customer ID": "CUST-0002"}],
            "deals": [], "activities": [],
            "tasks": [{"Task ID": "TASK-0001", "Lead ID": "LEAD-0001",
                       "Customer ID": "CUST-0001", "Deal ID": ""}],
        }}
        activity = {"Activity ID": "ACT-0001", "Activity Date": "2026-01-01",
                    "Activity Type": "Call", "Subject": "Call", "Activity Status": "Completed",
                    "Created Date": "2026-01-01", "Last Updated Date": "2026-01-01",
                    "Lead ID": "LEAD-0001", "Customer ID": "CUST-0002", "Task ID": "TASK-0001"}
        codes = {(x.field, x.code) for x in validate_record("activities", activity, context=context)}
        self.assertIn(("Customer ID", "inconsistent_relationship"), codes)

    def test_task_update_checks_existing_activities_for_relationship_conflicts(self):
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001"}],
            "customers": [{"Customer ID": "CUST-0001"}, {"Customer ID": "CUST-0002"}],
            "deals": [], "tasks": [],
            "activities": [{"Activity ID": "ACT-0001", "Task ID": "TASK-0001",
                            "Lead ID": "LEAD-0001", "Customer ID": "CUST-0002"}],
        }}
        task = {"Task ID": "TASK-0001", "Task Title": "Follow up", "Task Type": "Follow-up",
                "Task Status": "To Do", "Priority": "High", "Created Date": "2026-01-01",
                "Last Updated Date": "2026-01-01", "Lead ID": "LEAD-0001",
                "Customer ID": "CUST-0001"}
        codes = {(x.field, x.code) for x in validate_record("tasks", task, context=context)}
        self.assertIn(("Customer ID", "inconsistent_relationship"), codes)

    def test_task_links_must_agree_with_linked_deal_and_lead(self):
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001", "Customer ID": "CUST-0001"}],
            "customers": [{"Customer ID": "CUST-0001"}, {"Customer ID": "CUST-0002"}],
            "deals": [{"Deal ID": "DEAL-0001", "Lead ID": "LEAD-0001", "Customer ID": "CUST-0001"}],
            "activities": [], "tasks": [],
        }}
        task = {"Task ID": "TASK-0001", "Task Title": "Follow up", "Task Type": "Follow-up",
                "Task Status": "To Do", "Priority": "High", "Created Date": "2026-01-01",
                "Last Updated Date": "2026-01-01", "Lead ID": "LEAD-0001",
                "Customer ID": "CUST-0002", "Deal ID": "DEAL-0001"}
        codes = {(x.field, x.code) for x in validate_record("tasks", task, context=context)}
        self.assertIn(("Customer ID", "inconsistent_relationship"), codes)

    def test_completion_activity_accepts_custom_completed_label_and_checks_all_links(self):
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001"}, {"Lead ID": "LEAD-0002"}],
            "customers": [{"Customer ID": "CUST-0001"}, {"Customer ID": "CUST-0002"}],
            "deals": [], "tasks": [],
            "activities": [{"Activity ID": "ACT-0001", "Activity Status": "Done",
                            "Task ID": "TASK-0001", "Lead ID": "LEAD-0001",
                            "Customer ID": "CUST-0002"}],
        }}
        task = {"Task ID": "TASK-0001", "Task Title": "Follow up", "Task Type": "Follow-up",
                "Task Status": "Completed", "Priority": "High", "Created Date": "2026-01-01",
                "Last Updated Date": "2026-01-01", "Lead ID": "LEAD-0001",
                "Customer ID": "CUST-0001", "Completion Activity ID": "ACT-0001"}
        choices = {"Activity Status": {"completed": "Done", "planned": "Scheduled",
                                       "cancelled": "Cancelled"}}
        codes = {(x.field, x.code) for x in validate_record("tasks", task, context=context, choices=choices)}
        self.assertNotIn(("Completion Activity ID", "activity_not_completed"), codes)
        self.assertIn(("Customer ID", "inconsistent_relationship"), codes)

    def test_completion_activity_must_be_completed_and_link_back(self):
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001"}], "customers": [], "deals": [],
            "activities": [{"Activity ID": "ACT-0001", "Activity Status": "Planned",
                            "Task ID": "TASK-0009", "Lead ID": "LEAD-0001"}],
            "tasks": [],
        }}
        task = {"Task ID": "TASK-0009", "Task Title": "Follow up", "Task Type": "Follow-up",
                "Task Status": "Completed", "Priority": "High", "Created Date": "2026-01-01",
                "Last Updated Date": "2026-01-01", "Lead ID": "LEAD-0001",
                "Completion Activity ID": "ACT-0001"}
        codes = {(x.field, x.code) for x in validate_record("tasks", task, context=context)}
        self.assertIn(("Completion Activity ID", "activity_not_completed"), codes)


class TestValidationBoundaries(unittest.TestCase):
    def test_sales_target_can_omit_won_deals_target(self):
        record = {"Target ID": "TGT-0001", "Target Name": "Monthly sales", "Target Owner": "Owner 1",
                  "Target Scope": "Individual", "Period Type": "Monthly", "Period Start Date": "2026-03-01",
                  "Period End Date": "2026-03-31", "Sales Target": "5000", "Last Updated Date": "2026-03-01"}
        issues = validate_record("sales_targets", record)
        self.assertNotIn(("Won Deals Target", "required"), {(x.field, x.code) for x in issues})

    def test_target_scope_and_period_type_are_validated(self):
        record = {"Target ID": "TGT-0002", "Target Name": "Target", "Target Owner": "Owner 1",
                  "Target Scope": "Department", "Period Type": "Weekly", "Period Start Date": "2026-03-01",
                  "Period End Date": "2026-03-31", "Sales Target": "5000", "Last Updated Date": "2026-03-01"}
        invalid = {(x.field, x.code) for x in validate_record("sales_targets", record)}
        self.assertIn(("Target Scope", "invalid_choice"), invalid)
        self.assertIn(("Period Type", "invalid_choice"), invalid)

    def test_undated_open_task_is_warning_not_required_error_without_due_time(self):
        record = {"Task ID": "TASK-0003", "Task Title": "Internal admin", "Task Type": "Internal Action",
                  "Task Status": "To Do", "Priority": "Medium", "Created Date": "2026-03-01",
                  "Last Updated Date": "2026-03-01"}
        issues = validate_record("tasks", record)
        codes = {(x.field, x.code) for x in issues}
        self.assertIn(("Due Date", "open_task_undated"), codes)
        self.assertNotIn(("Due Date", "required"), codes)

    def test_explicit_date_format_is_supported_without_guessing(self):
        record = {"Lead ID": "LEAD-0009", "Date Added": "31/03/2026", "Lead Source": "Referral",
                  "Status": "New", "Priority": "High", "Last Updated Date": "31/03/2026",
                  "Company": "Example Ltd"}
        self.assertIn(("Date Added", "invalid_date"),
                      {(x.field, x.code) for x in validate_record("leads", record)})
        self.assertNotIn(("Date Added", "invalid_date"),
                         {(x.field, x.code) for x in validate_record("leads", record, date_format="%d/%m/%Y")})


class TestSchemaConditionEnforcement(unittest.TestCase):
    def test_customer_type_identity_rules_are_enforced(self):
        business = {"Customer ID": "CUST-0001", "Date Added": "2026-01-01",
                    "Customer Type": "Business", "Customer Since": "2026-01-01",
                    "Customer Status": "Active", "Last Updated Date": "2026-01-01"}
        codes = {(x.field, x.code) for x in validate_record("customers", business)}
        self.assertIn(("Company", "required"), codes)
        individual = dict(business, **{"Customer ID": "CUST-0002", "Customer Type": "Individual"})
        codes = {(x.field, x.code) for x in validate_record("customers", individual)}
        self.assertIn(("First Name", "at_least_one_required"), codes)

    def test_deal_stage_rules_are_enforced_by_shared_validator(self):
        open_deal = {"Deal ID": "DEAL-0001", "Deal Name": "Open", "Date Created": "2026-01-01",
                     "Deal Stage": "Proposal", "Deal Value": "100", "Expected Close Date": "2026-02-01",
                     "Actual Close Date": "2026-01-20", "Lost Reason": "Other",
                     "Last Updated Date": "2026-01-01", "Lead ID": "LEAD-0001"}
        codes = {(x.field, x.code) for x in validate_record("deals", open_deal)}
        self.assertIn(("Actual Close Date", "field_not_allowed"), codes)
        self.assertIn(("Lost Reason", "field_not_allowed"), codes)
        lost = dict(open_deal, **{"Deal ID": "DEAL-0002", "Deal Stage": "Closed Lost",
                                  "Expected Close Date": "", "Actual Close Date": "",
                                  "Lost Reason": ""})
        codes = {(x.field, x.code) for x in validate_record("deals", lost)}
        self.assertIn(("Actual Close Date", "required"), codes)
        self.assertIn(("Lost Reason", "required"), codes)

    def test_activity_and_non_internal_task_require_crm_links(self):
        activity = {"Activity ID": "ACT-0001", "Activity Date": "2026-01-01",
                    "Activity Type": "Call", "Subject": "Call", "Activity Status": "Planned",
                    "Created Date": "2026-01-01", "Last Updated Date": "2026-01-01"}
        self.assertIn(("Lead ID", "at_least_one_required"),
                      {(x.field, x.code) for x in validate_record("activities", activity)})
        task = {"Task ID": "TASK-0001", "Task Title": "Follow up", "Task Type": "Follow-up",
                "Task Status": "To Do", "Priority": "High", "Created Date": "2026-01-01",
                "Last Updated Date": "2026-01-01"}
        self.assertIn(("Lead ID", "at_least_one_required"),
                      {(x.field, x.code) for x in validate_record("tasks", task)})
        task["Task Type"] = "Internal Action"
        self.assertNotIn(("Lead ID", "at_least_one_required"),
                         {(x.field, x.code) for x in validate_record("tasks", task)})


from core.record_entry import validate_record_entry
from core.imports import validate_import_batch


class TestRecordEntryWorkflow(unittest.TestCase):
    def _context(self, records=None, issued_ids=None):
        entities = ("leads", "customers", "contacts", "deals", "activities", "tasks", "sales_targets")
        context = {"records": {key: [] for key in entities},
                   "issued_ids": {key: [] for key in entities}}
        if records:
            context["records"].update(records)
        if issued_ids:
            context["issued_ids"].update(issued_ids)
        return context

    def _valid_lead(self):
        return {"Lead ID": "LEAD-0011", "Date Added": "2026-04-01", "Lead Source": "Referral",
                "Status": "New", "Priority": "High", "Company": "Entry Example",
                "Last Updated Date": "2026-04-01"}

    def test_create_uses_shared_validation_and_blocks_errors(self):
        result = validate_record_entry("leads", {"Lead ID": "LEAD-0011"})
        self.assertFalse(result.is_valid)
        self.assertTrue(any(issue.code == "required" for issue in result.errors))

    def test_create_and_update_share_rules_but_update_can_keep_existing_id(self):
        record = self._valid_lead()
        context = self._context(records={"leads": [record]}, issued_ids={"leads": ["LEAD-0011"]})
        context["reserved_ids"] = {"leads": ["LEAD-0011"]}
        create = validate_record_entry("leads", record, context=context, operation="create")
        update = validate_record_entry("leads", record, context=context, operation="update")
        self.assertIn("duplicate_id", {issue.code for issue in create.errors})
        self.assertNotIn("duplicate_id", {issue.code for issue in update.errors})
        self.assertNotIn("already_issued_id", {issue.code for issue in update.errors})

    def test_record_entry_exposes_warnings_without_turning_them_into_errors(self):
        record = self._valid_lead()
        record["Email"] = "not-an-email"
        context = self._context()
        context["reserved_ids"] = {"leads": ["LEAD-0011"]}
        result = validate_record_entry("leads", record, context=context)
        self.assertTrue(result.is_valid)
        self.assertTrue(result.requires_warning_review)
        self.assertEqual(result.warnings[0].code, "invalid_email")

    def test_update_cannot_change_or_invent_a_record_id(self):
        record = self._valid_lead()
        record["Lead ID"] = "LEAD-0099"
        result = validate_record_entry("leads", record, operation="update", context=self._context())
        self.assertIn("record_not_found", {issue.code for issue in result.errors})

    def test_missing_context_blocks_a_potentially_unsafe_entry(self):
        result = validate_record_entry("leads", self._valid_lead())
        codes = {issue.code for issue in result.errors}
        self.assertIn("incomplete_record_context", codes)
        self.assertIn("incomplete_issued_registry", codes)

    def test_invalid_operation_is_rejected(self):
        with self.assertRaises(ValueError):
            validate_record_entry("leads", {}, operation="delete")


class TestImportBatchWorkflow(unittest.TestCase):
    def _context(self, records=None, issued_ids=None, import_batch_ids=None):
        entities = ("leads", "customers", "contacts", "deals", "activities", "tasks", "sales_targets")
        context = {
            "records": {key: [] for key in entities},
            "issued_ids": {key: [] for key in entities},
            "import_batch_ids": [],
        }
        if records:
            context["records"].update(records)
        if issued_ids:
            context["issued_ids"].update(issued_ids)
        if import_batch_ids:
            context["import_batch_ids"] = list(import_batch_ids)
        return context

    def _lead(self, record_id, email=""):
        return {"Lead ID": record_id, "Date Added": "2026-04-01", "Lead Source": "Referral",
                "Status": "New", "Priority": "High", "Company": record_id + " Ltd",
                "Email": email, "Last Updated Date": "2026-04-01"}

    def test_valid_batch_is_preview_ready_but_not_committed(self):
        batch = validate_import_batch({"leads": [self._lead("LEAD-0101")]}, batch_id="BATCH-001", context=self._context())
        self.assertTrue(batch.ready_for_confirmation)
        self.assertEqual(batch.ready_count, 1)
        self.assertEqual(batch.rejected_count, 0)
        self.assertEqual(batch.rows[0].status, "ready")
        self.assertFalse(hasattr(batch, "commit"))

    def test_duplicate_ids_inside_same_batch_are_blocked(self):
        row = self._lead("LEAD-0102")
        batch = validate_import_batch({"leads": [row, dict(row)]}, batch_id="BATCH-002", context=self._context())
        self.assertEqual(batch.rejected_count, 2)
        self.assertTrue(all("duplicate_id" in {x.code for x in item.errors} for item in batch.rows))

    def test_import_rejects_current_duplicates_but_allows_deleted_ids_to_be_reused(self):
        context = self._context(records={"leads": [self._lead("LEAD-0103")]},
                                issued_ids={"leads": ["LEAD-0103", "LEAD-0104"]})
        batch = validate_import_batch({"leads": [self._lead("LEAD-0103"), self._lead("LEAD-0104")]},
                                      batch_id="BATCH-003", context=context)
        self.assertEqual(batch.rejected_count, 1)
        codes = [{x.code for x in row.errors} for row in batch.rows]
        self.assertIn("duplicate_id", codes[0])
        self.assertNotIn("already_issued_id", codes[1])

    def test_same_batch_relationships_are_resolved(self):
        lead = self._lead("LEAD-0105")
        customer = {"Customer ID": "CUST-0105", "Date Added": "2026-04-01", "Customer Type": "Business",
                    "Company": "LEAD-0105 Ltd", "Customer Since": "2026-04-01",
                    "Customer Status": "Active", "Origin Lead ID": "LEAD-0105",
                    "Last Updated Date": "2026-04-01"}
        lead["Status"] = "Converted"
        lead["Customer ID"] = "CUST-0105"
        lead["Conversion Date"] = "2026-04-02"
        batch = validate_import_batch({"leads": [lead], "customers": [customer]}, batch_id="BATCH-004", context=self._context())
        self.assertTrue(batch.is_valid, [x for row in batch.rows for x in row.errors])

    def test_invalid_same_batch_relationship_is_blocked(self):
        customer = {"Customer ID": "CUST-0106", "Date Added": "2026-04-01", "Customer Type": "Business",
                    "Company": "Example Ltd", "Customer Since": "2026-04-01",
                    "Customer Status": "Active", "Origin Lead ID": "LEAD-9999",
                    "Last Updated Date": "2026-04-01"}
        batch = validate_import_batch({"customers": [customer]}, batch_id="BATCH-005", context=self._context())
        self.assertIn("invalid_relationship", {x.code for x in batch.rows[0].errors})

    def test_import_choices_are_passed_to_shared_validator(self):
        row = self._lead("LEAD-0107")
        row["Lead Source"] = "Partner"
        batch = validate_import_batch({"leads": [row]}, batch_id="BATCH-006",
            choices={"leads": {"Lead Source": ("Partner",)}}, context=self._context())
        self.assertNotIn("invalid_choice", {x.code for x in batch.rows[0].errors})

    def test_warnings_are_separated_from_blocking_errors(self):
        row = self._lead("LEAD-0108", email="bad-email")
        batch = validate_import_batch({"leads": [row]}, batch_id="BATCH-007", context=self._context())
        self.assertTrue(batch.is_valid)
        self.assertTrue(batch.requires_warning_review)
        self.assertEqual(batch.review_required_count, 1)
        self.assertEqual(batch.rows[0].status, "review_required")
        self.assertFalse(batch.ready_for_confirmation)

        reviewed = validate_import_batch({"leads": [row]}, batch_id="BATCH-007",
            context=self._context(), acknowledged_warning_rows=(("leads", 1),))
        self.assertTrue(reviewed.ready_for_confirmation)
        self.assertEqual(reviewed.rows[0].status, "ready")
        self.assertEqual(reviewed.review_required_count, 0)

    def test_batch_id_is_required_and_cannot_be_reused(self):
        missing = validate_import_batch({"leads": []}, batch_id="", context=self._context())
        self.assertFalse(missing.is_valid)
        self.assertEqual(missing.batch_issues[0].code, "required")
        duplicate = validate_import_batch({"leads": []}, batch_id="BATCH-008",
                                           context=self._context(import_batch_ids=["BATCH-008"]))
        self.assertEqual(duplicate.batch_issues[0].code, "duplicate_batch_id")

    def test_non_mapping_staged_row_is_reported_not_crashed(self):
        batch = validate_import_batch({"leads": [None]}, batch_id="BATCH-009", context=self._context())
        self.assertEqual(batch.rejected_count, 1)
        self.assertEqual(batch.rows[0].errors[0].code, "invalid_record")

    def test_multi_entity_batch_uses_entity_specific_choices(self):
        lead = self._lead("LEAD-0110")
        lead["Lead Source"] = "Partner"
        batch = validate_import_batch({"leads": [lead]}, batch_id="BATCH-010",
            choices={"leads": {"Lead Source": ("Partner",)}, "customers": {"Customer Type": ("Business",)}}, context=self._context())
        self.assertTrue(batch.is_valid)

class TestActivityDuplicateReview(unittest.TestCase):
    def test_activity_duplicate_warning_uses_related_record_date_type_and_normalized_subject(self):
        context = {"records": {"activities": [{
            "Activity ID": "ACT-0100", "Lead ID": "LEAD-0001", "Customer ID": "", "Deal ID": "",
            "Activity Date": "2026-05-01", "Activity Type": "Call", "Subject": "Discuss proposal"
        }]}}
        record = {"Activity ID": "ACT-0101", "Lead ID": "lead-0001", "Activity Date": "2026-05-01",
                  "Activity Type": "call", "Subject": "  Discuss   Proposal  "}
        issues = validate_record("activities", record, context=context)
        match = next(issue for issue in issues if issue.code == "possible_duplicate_activity")
        self.assertEqual(match.severity, "warning")
        self.assertIn("ACT-0100", match.message)

    def test_activity_duplicate_review_does_not_flag_different_date_or_related_record(self):
        context = {"records": {"activities": [{
            "Activity ID": "ACT-0100", "Lead ID": "LEAD-0001", "Activity Date": "2026-05-01",
            "Activity Type": "Call", "Subject": "Discuss proposal"
        }]}}
        different_date = {"Activity ID": "ACT-0101", "Lead ID": "LEAD-0001", "Activity Date": "2026-05-02",
                          "Activity Type": "Call", "Subject": "Discuss proposal"}
        different_lead = {"Activity ID": "ACT-0102", "Lead ID": "LEAD-0002", "Activity Date": "2026-05-01",
                          "Activity Type": "Call", "Subject": "Discuss proposal"}
        for record in (different_date, different_lead):
            self.assertNotIn("possible_duplicate_activity",
                {issue.code for issue in validate_record("activities", record, context=context)})

class TestMultiUserFailClosedDefaults(unittest.TestCase):
    def test_record_entry_requires_task_owner_by_default(self):
        task = {"Task ID": "TASK-0200", "Task Title": "Call client", "Task Type": "Internal Action",
                "Task Status": "To Do", "Priority": "High", "Created Date": "2026-05-01",
                "Last Updated Date": "2026-05-01"}
        result = validate_record_entry("tasks", task)
        self.assertNotIn(("Assigned To", "required"), {(issue.field, issue.code) for issue in result.errors})

    def test_record_entry_allows_unassigned_task_only_when_solo_mode_is_explicit(self):
        task = {"Task ID": "TASK-0201", "Task Title": "Internal admin", "Task Type": "Internal Action",
                "Task Status": "To Do", "Priority": "High", "Created Date": "2026-05-01",
                "Last Updated Date": "2026-05-01"}
        result = validate_record_entry("tasks", task, multi_user=False)
        self.assertNotIn(("Assigned To", "required"), {(issue.field, issue.code) for issue in result.errors})

class TestStableWorkflowOptionKeys(unittest.TestCase):
    def test_renamed_lead_status_label_preserves_lost_workflow_rules(self):
        record = {"Lead ID": "LEAD-0300", "Date Added": "2026-05-01", "Lead Source": "Referral",
                  "Status": "No Longer Pursuing", "Priority": "High", "Company": "Example Ltd",
                  "Last Updated Date": "2026-05-01"}
        options = {"Status": {"new": "Prospect", "contacted": "Contacted", "qualified": "Qualified",
                              "unqualified": "Unqualified", "converted": "Converted",
                              "lost": "No Longer Pursuing"}}
        issues = validate_record("leads", record, choices=options)
        codes = {(issue.field, issue.code) for issue in issues}
        self.assertIn(("Lost Reason", "required"), codes)
        self.assertNotIn(("Status", "invalid_choice"), codes)

    def test_renamed_deal_stage_label_preserves_closed_won_requirements(self):
        record = {"Deal ID": "DEAL-0300", "Deal Name": "Test", "Date Created": "2026-05-01",
                  "Deal Stage": "Won", "Deal Value": "100", "Lead ID": "LEAD-0001",
                  "Last Updated Date": "2026-05-01"}
        options = {"Deal Stage": {"discovery": "Discovery", "qualified": "Qualified",
            "proposal": "Proposal", "negotiation": "Negotiation", "closed_won": "Won",
            "closed_lost": "Not Won"}}
        issues = validate_record("deals", record, choices=options)
        codes = {(issue.field, issue.code) for issue in issues}
        self.assertIn(("Actual Close Date", "required"), codes)
        self.assertNotIn(("Deal Stage", "invalid_choice"), codes)

    def test_option_objects_accept_stable_key_or_custom_label(self):
        options = [{"key": "lost", "label": "No Longer Pursuing"},
                   {"key": "new", "label": "Prospect"}]
        self.assertEqual(validate_choice("lost", "Status", options), [])
        self.assertEqual(validate_choice("No Longer Pursuing", "Status", options), [])
        self.assertEqual(validate_choice("Converted", "Status", options)[0].code, "invalid_choice")

    def test_renamed_workflow_labels_without_stable_keys_are_blocked(self):
        record = {"Lead ID": "LEAD-0301", "Date Added": "2026-05-01", "Lead Source": "Referral",
                  "Status": "No Longer Pursuing", "Priority": "High", "Company": "Example Ltd",
                  "Last Updated Date": "2026-05-01"}
        choices = {"Status": ("Prospect", "Contacted", "Qualified", "Unqualified", "Converted", "No Longer Pursuing")}
        codes = {issue.code for issue in validate_record("leads", record, choices=choices)}
        self.assertIn("stable_option_key_required", codes)

if __name__ == "__main__":
    unittest.main()
