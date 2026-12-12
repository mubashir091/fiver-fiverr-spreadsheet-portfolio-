"""Sales Target record validation and permanent-ID acceptance checks."""
import tempfile
import unittest
from pathlib import Path

from core.ids import DuplicateRecordIDError, SQLiteIDRegistry
from core.record_entry import (
    abandon_record_entry_id,
    build_record_entry_validation_context,
    confirm_record_entry_saved,
    reserve_record_entry_id,
    validate_record_entry,
)
from core.validation import validate_record


class TestSalesTargetDuplicateWarnings(unittest.TestCase):
    def setUp(self):
        self.target = {
            "Target ID": "TGT-0003",
            "Target Name": "Q4 Team Target",
            "Target Owner": "Sales Team",
            "Target Scope": "Team",
            "Period Type": "Quarterly",
            "Period Start Date": "2026-10-01",
            "Period End Date": "2026-12-31",
            "Sales Target": "10000",
            "Won Deals Target": "",
            "Last Updated Date": "2026-10-01",
        }

    def validate(self, existing, owner_ids, resolved_owner_id="TEAM-01"):
        context = {
            "records": {"sales_targets": existing},
            "target_owner_ids": owner_ids,
            "resolved_target_owner_id": resolved_owner_id,
        }
        return validate_record("sales_targets", self.target, context=context)

    def test_same_stable_owner_scope_and_exact_period_warns(self):
        existing = dict(self.target, **{"Target ID": "TGT-0001", "Target Name": "Earlier entry"})
        issues = self.validate([existing], {"TGT-0001": "TEAM-01"})
        self.assertIn("possible_duplicate_target", {issue.code for issue in issues})
        warning = next(issue for issue in issues if issue.code == "possible_duplicate_target")
        self.assertEqual(warning.severity, "warning")

    def test_same_display_name_but_different_stable_owner_does_not_warn(self):
        existing = dict(self.target, **{"Target ID": "TGT-0001"})
        issues = self.validate([existing], {"TGT-0001": "TEAM-02"})
        self.assertNotIn("possible_duplicate_target", {issue.code for issue in issues})

    def test_different_scope_does_not_warn(self):
        existing = dict(self.target, **{"Target ID": "TGT-0001", "Target Scope": "Individual"})
        issues = self.validate([existing], {"TGT-0001": "TEAM-01"})
        self.assertNotIn("possible_duplicate_target", {issue.code for issue in issues})

    def test_overlapping_but_not_identical_periods_remain_allowed(self):
        existing = dict(self.target, **{
            "Target ID": "TGT-0001",
            "Period Type": "Custom",
            "Period Start Date": "2026-11-01",
            "Period End Date": "2027-01-31",
        })
        issues = self.validate([existing], {"TGT-0001": "TEAM-01"})
        self.assertNotIn("possible_duplicate_target", {issue.code for issue in issues})


class TestSalesTargetPermanentIDs(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.registry = SQLiteIDRegistry(Path(self.temp_dir.name) / "crm_ids.sqlite3")

    def valid_target(self):
        return {
            "Target Name": "Q4 Individual Target",
            "Target Owner": "Alex Morgan",
            "Target Scope": "Individual",
            "Period Type": "Quarterly",
            "Period Start Date": "2026-10-01",
            "Period End Date": "2026-12-31",
            "Sales Target": "5000",
            "Won Deals Target": "4",
            "Last Updated Date": "2026-10-01",
        }

    def test_target_create_reserves_validates_and_issues_fixed_id(self):
        record = reserve_record_entry_id("sales_targets", self.valid_target(), self.registry)
        self.assertEqual(record["Target ID"], "TGT-0001")
        entities = ("leads", "customers", "deals", "activities", "tasks", "sales_targets")
        existing = {entity: [] for entity in entities}
        context = build_record_entry_validation_context(
            existing, self.registry, reserved_entity="sales_targets",
            reserved_record_id=record["Target ID"],
            resolved_target_owner_id="OWN-01",
            resolved_target_scope="individual",
        )
        result = validate_record_entry("sales_targets", record, context=context)
        self.assertTrue(result.is_valid, result.errors)
        confirm_record_entry_saved("sales_targets", record, self.registry)
        self.assertEqual(self.registry.get_state("sales_targets", "TGT-0001"), "issued")
        self.assertEqual(self.registry.reserve_id("sales_targets"), "TGT-0002")

    def test_target_create_requires_resolved_owner_identity(self):
        record = reserve_record_entry_id("sales_targets", self.valid_target(), self.registry)
        entities = ("leads", "customers", "deals", "activities", "tasks", "sales_targets")
        context = build_record_entry_validation_context(
            {entity: [] for entity in entities}, self.registry,
            reserved_entity="sales_targets", reserved_record_id=record["Target ID"],
        )
        result = validate_record_entry("sales_targets", record, context=context)
        self.assertIn("target_owner_unresolved", {issue.code for issue in result.errors})
        self.assertIn("target_owner_scope_unresolved", {issue.code for issue in result.errors})

    def test_target_owner_identity_type_must_match_target_scope(self):
        record = reserve_record_entry_id("sales_targets", self.valid_target(), self.registry)
        entities = ("leads", "customers", "deals", "activities", "tasks", "sales_targets")
        context = build_record_entry_validation_context(
            {entity: [] for entity in entities}, self.registry,
            reserved_entity="sales_targets", reserved_record_id=record["Target ID"],
            resolved_target_owner_id="TEAM-01", resolved_target_scope="team",
        )
        result = validate_record_entry("sales_targets", record, context=context)
        self.assertIn("target_owner_scope_mismatch", {issue.code for issue in result.errors})

    def test_abandoned_target_id_is_never_reused(self):
        record = reserve_record_entry_id("sales_targets", self.valid_target(), self.registry)
        abandon_record_entry_id("sales_targets", record, self.registry)
        self.assertEqual(self.registry.reserve_id("sales_targets"), "TGT-0002")
        self.assertEqual(self.registry.get_state("sales_targets", "TGT-0001"), "abandoned")

    def test_imported_target_id_advances_counter_and_cannot_be_reused(self):
        imported = dict(self.valid_target(), **{"Target ID": "TGT-0012"})
        self.assertEqual(
            self.registry.register_imported_ids_batch(
                "TARGET-IMPORT-001", {"sales_targets": [imported]}
            ),
            1,
        )
        self.assertEqual(self.registry.reserve_id("sales_targets"), "TGT-0013")
        with self.assertRaises(DuplicateRecordIDError):
            self.registry.register_imported_id("sales_targets", "TGT-0012")


if __name__ == "__main__":
    unittest.main()
