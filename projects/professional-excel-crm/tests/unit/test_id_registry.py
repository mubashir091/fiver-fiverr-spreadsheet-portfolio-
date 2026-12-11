"""Persistence and non-reuse tests for the permanent CRM ID registry."""
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import shutil
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Protection

from core.ids import (
    DuplicateRecordIDError,
    InvalidRecordIDError,
    ReservationStateError,
    SQLiteIDRegistry,
    format_record_id,
)


ENTITIES = ("leads", "customers", "deals", "activities", "tasks", "sales_targets")
ID_HEADERS = {
    "leads": "Lead ID",
    "customers": "Customer ID",
    "deals": "Deal ID",
    "activities": "Activity ID",
    "tasks": "Task ID",
    "sales_targets": "Target ID",
}


class TestSQLiteIDRegistry(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.database = Path(self.temp_dir.name) / "crm_ids.sqlite3"
        self.registry = SQLiteIDRegistry(self.database)

    def test_reservations_are_persisted_before_return_and_survive_reopen(self):
        reserved = self.registry.reserve_id("leads")
        self.assertEqual(reserved, "LEAD-0001")
        self.assertEqual(self.registry.get_state("leads", reserved), "reserved")
        reopened = SQLiteIDRegistry(self.database)
        self.assertEqual(reopened.reserve_id("leads"), "LEAD-0002")
        self.assertEqual(reopened.list_issued_ids("leads"), ["LEAD-0001", "LEAD-0002"])

    def test_abandoned_ids_are_never_reissued(self):
        first = self.registry.reserve_id("customers")
        self.registry.abandon_reservation("customers", first)
        second = self.registry.reserve_id("customers")
        self.assertEqual(first, "CUST-0001")
        self.assertEqual(second, "CUST-0002")
        self.assertEqual(self.registry.get_state("customers", first), "abandoned")
        self.assertIn(first, self.registry.list_issued_ids("customers"))

    def test_only_reserved_ids_can_be_confirmed_or_abandoned(self):
        record_id = self.registry.reserve_id("deals")
        self.registry.mark_issued("deals", record_id)
        self.assertEqual(self.registry.get_state("deals", record_id), "issued")
        with self.assertRaises(ReservationStateError):
            self.registry.abandon_reservation("deals", record_id)
        with self.assertRaises(ReservationStateError):
            self.registry.mark_issued("deals", record_id)

    def test_imported_ids_are_registered_and_advance_counter(self):
        self.registry.register_imported_id("activities", "ACT-0099")
        self.assertEqual(self.registry.reserve_id("activities"), "ACT-0100")
        self.assertEqual(self.registry.get_state("activities", "ACT-0099"), "imported")

    def test_duplicate_imported_id_is_blocked_case_insensitively(self):
        self.registry.register_imported_id("tasks", "TASK-0007")
        with self.assertRaises(DuplicateRecordIDError):
            self.registry.register_imported_id("tasks", "task-0007")

    def test_invalid_imported_ids_are_rejected(self):
        for value in ("LEAD-0001", "CUST-1", "CUST-ABCD", "", None):
            with self.subTest(value=value):
                with self.assertRaises(InvalidRecordIDError):
                    self.registry.register_imported_id("customers", value)

    def test_bootstrap_preserves_existing_ids_and_is_idempotent(self):
        records = {
            "leads": [{"Lead ID": "LEAD-0002"}, {"Lead ID": "LEAD-0012"}],
            "customers": [{"Customer ID": "CUST-0004"}],
        }
        self.assertEqual(self.registry.bootstrap_existing_ids(records), 3)
        self.assertEqual(self.registry.bootstrap_existing_ids(records), 0)
        self.assertEqual(self.registry.reserve_id("leads"), "LEAD-0013")
        self.assertEqual(self.registry.reserve_id("customers"), "CUST-0005")

    def test_bootstrap_rejects_duplicate_ids_in_source_workbook(self):
        records = {"leads": [{"Lead ID": "LEAD-0001"}, {"Lead ID": "lead-0001"}]}
        with self.assertRaises(DuplicateRecordIDError):
            self.registry.bootstrap_existing_ids(records)
        self.assertEqual(self.registry.list_issued_ids("leads"), [])

    def test_bootstrap_rejects_malformed_existing_ids(self):
        with self.assertRaises(InvalidRecordIDError):
            self.registry.bootstrap_existing_ids({"leads": [{"Lead ID": "LEAD-01"}]})

    def test_counters_are_independent_by_entity(self):
        self.assertEqual(self.registry.reserve_id("leads"), "LEAD-0001")
        self.assertEqual(self.registry.reserve_id("customers"), "CUST-0001")
        self.assertEqual(self.registry.reserve_id("leads"), "LEAD-0002")

    def test_concurrent_reservations_are_unique_and_monotonic(self):
        def reserve_one(_):
            return SQLiteIDRegistry(self.database).reserve_id("leads")

        with ThreadPoolExecutor(max_workers=8) as executor:
            ids = list(executor.map(reserve_one, range(32)))
        self.assertEqual(len(ids), len(set(ids)))
        sequences = sorted(int(value.split("-")[1]) for value in ids)
        self.assertEqual(sequences, list(range(1, 33)))

    def test_sequence_width_expands_without_rewriting_old_ids(self):
        self.registry.register_imported_id("leads", "LEAD-9999")
        self.assertEqual(self.registry.reserve_id("leads"), "LEAD-10000")
        self.assertIn("LEAD-9999", self.registry.list_issued_ids("leads"))

    def test_validation_context_includes_reserved_and_abandoned_ids(self):
        reserved = self.registry.reserve_id("leads")
        abandoned = self.registry.reserve_id("leads")
        self.registry.abandon_reservation("leads", abandoned)
        context = self.registry.validation_context()
        self.assertEqual(context["issued_ids"]["leads"], [reserved, abandoned])
        self.assertEqual(set(context["issued_ids"]), set(ENTITIES))

    def test_backup_is_consistent_and_reopenable(self):
        self.registry.register_imported_id("sales_targets", "TGT-0008")
        backup = Path(self.temp_dir.name) / "backup" / "crm_ids_backup.sqlite3"
        self.registry.backup_to(backup)
        restored = SQLiteIDRegistry(backup)
        self.assertEqual(restored.list_issued_ids("sales_targets"), ["TGT-0008"])
        self.assertEqual(restored.integrity_check(), ["ok"])

    def test_integrity_check_passes_after_reservation_and_import(self):
        self.registry.reserve_id("leads")
        self.registry.register_imported_id("customers", "CUST-0020")
        self.assertEqual(self.registry.integrity_check(), ["ok"])

    def test_in_memory_registry_is_rejected(self):
        with self.assertRaises(ValueError):
            SQLiteIDRegistry(":memory:")

    def test_unknown_entity_is_rejected(self):
        with self.assertRaises(ValueError):
            self.registry.reserve_id("companies")


class TestWorkbookNativeReservationQueuePrototype(unittest.TestCase):
    """Evidence test: protected worksheet queues are a weak single-file fallback."""

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.path = Path(self.temp_dir.name) / "queue.xlsx"
        self._build_prototype(self.path)

    @staticmethod
    def _build_prototype(path):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Settings"
        sheet.append(["Entity", "Reserved ID", "Status"])
        row_number = 2
        prefixes = {"leads": "LEAD", "customers": "CUST"}
        for entity_key, prefix in prefixes.items():
            for sequence in range(1, 3):
                sheet.append([entity_key, format_record_id(prefix, sequence), "Available"])
                sheet.cell(row_number, 1).protection = Protection(locked=True)
                sheet.cell(row_number, 2).protection = Protection(locked=True)
                sheet.cell(row_number, 3).protection = Protection(locked=False)
                row_number += 1
        validation = DataValidation(type="list", formula1='"Available,Reserved,Issued,Abandoned"')
        sheet.add_data_validation(validation)
        validation.add("C2:C5")
        sheet.protection.sheet = True
        sheet.protection.set_password("prototype-only")
        workbook.save(path)

    def test_queue_prototype_is_protected_but_requires_editable_status_cells(self):
        workbook = load_workbook(self.path)
        sheet = workbook["Settings"]
        self.assertTrue(sheet.protection.sheet)
        self.assertTrue(sheet["B2"].protection.locked)
        self.assertFalse(sheet["C2"].protection.locked)
        self.assertEqual(sheet["B2"].value, "LEAD-0001")

    def test_independent_workbook_copies_can_issue_the_same_preallocated_id(self):
        copy_path = Path(self.temp_dir.name) / "queue-copy.xlsx"
        shutil.copy2(self.path, copy_path)
        for path in (self.path, copy_path):
            workbook = load_workbook(path)
            workbook["Settings"]["C2"] = "Issued"
            workbook.save(path)
        first = load_workbook(self.path, data_only=True)["Settings"]["B2"].value
        second = load_workbook(copy_path, data_only=True)["Settings"]["B2"].value
        self.assertEqual(first, second)
        self.assertEqual(first, "LEAD-0001")

    def test_editable_status_can_be_reset_and_does_not_prove_non_reuse(self):
        workbook = load_workbook(self.path)
        sheet = workbook["Settings"]
        sheet["C2"] = "Issued"
        sheet["C2"] = "Available"
        workbook.save(self.path)
        reopened = load_workbook(self.path, data_only=True)
        self.assertEqual(reopened["Settings"]["C2"].value, "Available")


if __name__ == "__main__":
    unittest.main()
