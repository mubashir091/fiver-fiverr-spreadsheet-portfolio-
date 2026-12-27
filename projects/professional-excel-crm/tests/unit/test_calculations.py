"""Focused tests for specification-based CRM calculated fields."""
import unittest
from datetime import date
from decimal import Decimal

from core.calculations import (
    calculate_last_contact_date,
    calculate_next_follow_up_date,
    calculate_stage_probability,
    calculate_weighted_forecast_value,
)


class TestLeadAndCustomerDateCalculations(unittest.TestCase):
    def setUp(self):
        self.activity_types = [
            {"Activity Type Key": "call", "Display Name": "Phone Call",
             "Counts as Last Contact?": "Yes", "Active": "Yes"},
            {"Activity Type Key": "note", "Display Name": "Internal Note",
             "Counts as Last Contact?": "No", "Active": "Yes"},
        ]
        self.activity_statuses = {
            "completed": "Done",
            "planned": "Scheduled",
            "cancelled": "Voided",
        }

    def test_last_contact_uses_latest_completed_contact_and_excludes_future(self):
        activities = [
            {"Lead ID": "LEAD-1", "Activity Date": "2026-12-01",
             "Activity Type": "call", "Activity Status": "Done"},
            {"Lead ID": "LEAD-1", "Activity Date": "2026-12-05",
             "Activity Type": "Phone Call", "Activity Status": "completed"},
            {"Lead ID": "LEAD-1", "Activity Date": "2026-12-09",
             "Activity Type": "call", "Activity Status": "planned"},
            {"Lead ID": "LEAD-1", "Activity Date": "2026-12-11",
             "Activity Type": "call", "Activity Status": "cancelled"},
            {"Lead ID": "LEAD-1", "Activity Date": "2026-12-10",
             "Activity Type": "note", "Activity Status": "completed"},
            {"Lead ID": "LEAD-1", "Activity Date": "2026-12-20",
             "Activity Type": "call", "Activity Status": "completed"},
            {"Lead ID": "LEAD-2", "Activity Date": "2026-12-07",
             "Activity Type": "call", "Activity Status": "completed"},
        ]
        result = calculate_last_contact_date(
            "LEAD-1", activities, activity_type_settings=self.activity_types,
            activity_status_choices=self.activity_statuses, today=date(2026, 12, 12),
        )
        self.assertEqual(result, date(2026, 12, 5))

    def test_last_contact_supports_customer_link_and_stable_type_key(self):
        activities = [
            {"Customer ID": "CUST-9", "Activity Date": "2026-12-06",
             "Activity Type": "call", "Activity Status": "completed"},
        ]
        result = calculate_last_contact_date(
            "CUST-9", activities, activity_type_settings=self.activity_types,
            entity_field="Customer ID", today=date(2026, 12, 12),
        )
        self.assertEqual(result, date(2026, 12, 6))

    def test_last_contact_is_blank_when_no_qualifying_activity_exists(self):
        self.assertIsNone(calculate_last_contact_date(
            "LEAD-1", [], activity_type_settings=self.activity_types,
            today=date(2026, 12, 12),
        ))

    def test_next_follow_up_uses_earliest_open_eligible_task_including_overdue(self):
        task_types = [
            {"Task Type Key": "follow_up", "Display Name": "Follow-up",
             "Include in Next Follow-up Date?": "Yes"},
            {"Task Type Key": "internal", "Display Name": "Internal Action",
             "Include in Next Follow-up Date?": "No"},
        ]
        task_statuses = {
            "to_do": "Queued",
            "in_progress": "Working",
            "waiting": "Waiting",
            "completed": "Done",
            "cancelled": "Voided",
        }
        tasks = [
            {"Lead ID": "LEAD-1", "Task Type": "follow_up", "Task Status": "Queued",
             "Due Date": "2026-12-01"},
            {"Lead ID": "LEAD-1", "Task Type": "Follow-up", "Task Status": "Working",
             "Due Date": "2026-12-04"},
            {"Lead ID": "LEAD-1", "Task Type": "follow_up", "Task Status": "Done",
             "Due Date": "2026-11-30"},
            {"Lead ID": "LEAD-1", "Task Type": "follow_up", "Task Status": "Voided",
             "Due Date": "2026-11-29"},
            {"Lead ID": "LEAD-1", "Task Type": "internal", "Task Status": "Queued",
             "Due Date": "2026-11-28"},
            {"Lead ID": "LEAD-1", "Task Type": "follow_up", "Task Status": "Queued",
             "Due Date": ""},
            {"Lead ID": "LEAD-2", "Task Type": "follow_up", "Task Status": "Queued",
             "Due Date": "2026-11-27"},
        ]
        result = calculate_next_follow_up_date(
            "LEAD-1", tasks, task_type_settings=task_types,
            task_status_choices=task_statuses,
        )
        self.assertEqual(result, date(2026, 12, 1))

    def test_next_follow_up_supports_customer_link_and_returns_none_without_due_date(self):
        tasks = [
            {"Customer ID": "CUST-2", "Task Type": "follow_up", "Task Status": "To Do",
             "Due Date": ""},
        ]
        result = calculate_next_follow_up_date(
            "CUST-2", tasks,
            task_type_settings={"follow_up": {"label": "Follow-up",
                                               "include_in_next_follow_up_date": True}},
            entity_field="Customer ID",
        )
        self.assertIsNone(result)


class TestDealForecastCalculations(unittest.TestCase):
    def setUp(self):
        self.stages = [
            {"Stage Key": "discovery", "Stage Name": "Discovery",
             "Probability": "10%", "Stage Category": "Open", "Active": "Yes"},
            {"Stage Key": "custom_review", "Stage Name": "Technical Review",
             "Probability": Decimal("0.35"), "Stage Category": "Open", "Active": "Yes"},
            {"Stage Key": "won", "Stage Name": "Successfully Won",
             "Probability": "100%", "Stage Category": "Won", "Active": "Yes"},
            {"Stage Key": "lost", "Stage Name": "Not Proceeding",
             "Probability": "0%", "Stage Category": "Lost", "Active": "Yes"},
        ]

    def test_stage_probability_uses_settings_and_supports_custom_labels(self):
        result = calculate_stage_probability(
            {"Deal Stage": "Technical Review"}, self.stages,
        )
        self.assertEqual(result.value, Decimal("0.35"))
        self.assertEqual(result.issues, ())

    def test_stage_probability_can_resolve_stable_stage_key(self):
        result = calculate_stage_probability({"Deal Stage": "discovery"}, self.stages)
        self.assertEqual(result.value, Decimal("0.10"))

    def test_weighted_forecast_multiplies_deal_value_by_probability(self):
        result = calculate_weighted_forecast_value(
            {"Deal Stage": "Discovery", "Deal Value": "1250.00"}, self.stages,
        )
        self.assertEqual(result.value, Decimal("125.000"))
        self.assertEqual(result.issues, ())

    def test_closed_won_and_lost_are_excluded_from_open_weighted_forecast(self):
        for stage in ("Successfully Won", "Not Proceeding"):
            with self.subTest(stage=stage):
                result = calculate_weighted_forecast_value(
                    {"Deal Stage": stage, "Deal Value": "900"}, self.stages,
                )
                self.assertIsNone(result.value)
                self.assertEqual(result.issues, ())

    def test_invalid_or_missing_stage_mapping_is_flagged_and_excluded(self):
        result = calculate_weighted_forecast_value(
            {"Deal Stage": "Unmapped Stage", "Deal Value": "900"}, self.stages,
        )
        self.assertIsNone(result.value)
        self.assertTrue(result.issues)

    def test_invalid_probability_is_flagged_and_excluded(self):
        stages = [{"Stage Key": "bad", "Stage Name": "Bad",
                   "Probability": "140%", "Stage Category": "Open"}]
        result = calculate_weighted_forecast_value(
            {"Deal Stage": "Bad", "Deal Value": "900"}, stages,
        )
        self.assertIsNone(result.value)
        self.assertIn("between 0% and 100%", result.issues[0])

    def test_closed_stage_probability_must_preserve_semantic_category(self):
        stages = [{"Stage Key": "won", "Stage Name": "Won",
                   "Probability": "75%", "Stage Category": "Won"}]
        result = calculate_stage_probability({"Deal Stage": "Won"}, stages)
        self.assertIsNone(result.value)
        self.assertTrue(result.issues)

    def test_invalid_deal_value_is_flagged_and_excluded(self):
        for value in ("", "-5", "not-a-number"):
            with self.subTest(value=value):
                result = calculate_weighted_forecast_value(
                    {"Deal Stage": "Discovery", "Deal Value": value}, self.stages,
                )
                self.assertIsNone(result.value)
                self.assertTrue(result.issues)



class TestLeadConversionMetrics(unittest.TestCase):
    def setUp(self):
        self.leads = [
            {"Lead ID": "L1", "Date Added": "2026-12-01", "Lead Source": "Website", "Lead Owner": "A", "Status": "New"},
            {"Lead ID": "L2", "Date Added": "2026-12-02", "Lead Source": "Website", "Lead Owner": "A", "Status": "Qualified"},
            {"Lead ID": "L3", "Date Added": "2026-12-03", "Lead Source": "Referral", "Lead Owner": "A", "Status": "Converted"},
            {"Lead ID": "L4", "Date Added": "2026-12-04", "Lead Source": "Referral", "Lead Owner": "B", "Status": "Lost"},
            {"Lead ID": "L5", "Date Added": "2026-12-05", "Lead Source": "Website", "Lead Owner": "A", "Status": "Unqualified"},
            {"Lead ID": "L6", "Date Added": "2026-12-06", "Lead Source": "Website", "Lead Owner": "A", "Status": "Converted"},
        ]

    def test_overall_conversion_uses_all_statuses_in_denominator(self):
        from core.calculations import calculate_lead_conversion_metrics
        result = calculate_lead_conversion_metrics(self.leads)
        self.assertEqual(result["total_leads"], 6)
        self.assertEqual(result["qualified_leads"], 1)
        self.assertEqual(result["converted_leads"], 2)
        self.assertEqual(result["conversion_rate"], Decimal("2") / Decimal("6"))
        self.assertEqual(result["qualified_lead_rate"], Decimal("1") / Decimal("6"))

    def test_source_conversion_uses_same_all_status_denominator_per_source(self):
        from core.calculations import calculate_lead_conversion_metrics
        result = calculate_lead_conversion_metrics(self.leads)
        self.assertEqual(result["by_source"]["Website"]["total_leads"], 4)
        self.assertEqual(result["by_source"]["Website"]["converted_leads"], 1)
        self.assertEqual(result["by_source"]["Website"]["conversion_rate"], Decimal("0.25"))
        self.assertEqual(result["by_source"]["Referral"]["total_leads"], 2)
        self.assertEqual(result["by_source"]["Referral"]["conversion_rate"], Decimal("0.5"))

    def test_date_and_owner_filters_define_the_cohort(self):
        from core.calculations import calculate_lead_conversion_metrics
        result = calculate_lead_conversion_metrics(
            self.leads, date_from=date(2026, 12, 2), date_to=date(2026, 12, 6),
            lead_owner="a",
        )
        self.assertEqual(result["total_leads"], 4)
        self.assertEqual(result["converted_leads"], 2)
        self.assertEqual(set(result["by_source"]), {"Referral", "Website"})

    def test_source_filter_limits_overall_cohort_to_that_source(self):
        from core.calculations import calculate_lead_conversion_metrics
        result = calculate_lead_conversion_metrics(self.leads, lead_source="website")
        self.assertEqual(result["total_leads"], 4)
        self.assertEqual(result["converted_leads"], 1)

    def test_status_is_not_an_input_filter_and_empty_cohort_has_zero_rates(self):
        from core.calculations import calculate_lead_conversion_metrics
        result = calculate_lead_conversion_metrics([])
        self.assertEqual(result["total_leads"], 0)
        self.assertEqual(result["conversion_rate"], Decimal("0"))
        self.assertEqual(result["qualified_lead_rate"], Decimal("0"))

    def test_invalid_date_range_is_rejected(self):
        from core.calculations import calculate_lead_conversion_metrics
        with self.assertRaisesRegex(ValueError, "date_from"):
            calculate_lead_conversion_metrics(
                self.leads, date_from=date(2026, 12, 10), date_to=date(2026, 12, 1)
            )



if __name__ == "__main__":
    unittest.main()
