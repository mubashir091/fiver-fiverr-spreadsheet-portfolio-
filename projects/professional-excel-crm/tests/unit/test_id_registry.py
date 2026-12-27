"""Persistence and non-reuse tests for the permanent CRM ID registry."""
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from pathlib import Path
import shutil
import sqlite3
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Protection

from core.ids import (
    DuplicateBatchIDError,
    DuplicateRecordIDError,
    InvalidRecordIDError,
    ReservationStateError,
    SQLiteIDRegistry,
    format_record_id,
)
from core.record_entry import (
    build_record_entry_validation_context,
    reserve_record_entry_id,
    confirm_record_entry_saved,
    abandon_record_entry_id,
    validate_record_entry,
)
from core.imports import (
    build_import_validation_context,
    validate_import_batch,
    register_validated_import_batch,
)


ENTITIES = ("leads", "customers", "contacts", "deals", "activities", "tasks", "sales_targets")

def _reserve_in_separate_process(database_path):
    return SQLiteIDRegistry(database_path).reserve_id("leads")

ID_HEADERS = {
    "leads": "Lead ID",
    "customers": "Customer ID",
    "contacts": "Contact ID",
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

    def test_noncanonical_extra_leading_zeroes_are_rejected(self):
        with self.assertRaises(InvalidRecordIDError):
            self.registry.register_imported_id("leads", "LEAD-00001")

    def test_invalid_imported_ids_are_rejected(self):
        for value in ("LEAD-0001", "CUST-1", "CUST-ABCD", "", None):
            with self.subTest(value=value):
                with self.assertRaises(InvalidRecordIDError):
                    self.registry.register_imported_id("customers", value)

    def test_bootstrap_preserves_existing_ids_and_is_idempotent(self):
        records = {key: [] for key in ENTITIES}
        records["leads"] = [{"Lead ID": "LEAD-0002"}, {"Lead ID": "LEAD-0012"}]
        records["customers"] = [{"Customer ID": "CUST-0004"}]
        self.assertEqual(self.registry.bootstrap_existing_ids(records), 3)
        self.assertEqual(self.registry.bootstrap_existing_ids(records), 0)
        self.assertEqual(self.registry.reserve_id("leads"), "LEAD-0013")
        self.assertEqual(self.registry.reserve_id("customers"), "CUST-0005")

    def test_bootstrap_reconciles_reserved_id_found_in_saved_workbook(self):
        record_id = self.registry.reserve_id("leads")
        records = {key: [] for key in ENTITIES}
        records["leads"] = [{"Lead ID": record_id}]
        self.registry.bootstrap_existing_ids(records)
        self.assertEqual(self.registry.get_state("leads", record_id), "issued")

    def test_bootstrap_rejects_duplicate_ids_in_source_workbook(self):
        records = {key: [] for key in ENTITIES}
        records["leads"] = [{"Lead ID": "LEAD-0001"}, {"Lead ID": "lead-0001"}]
        with self.assertRaises(DuplicateRecordIDError):
            self.registry.bootstrap_existing_ids(records)
        self.assertEqual(self.registry.list_issued_ids("leads"), [])

    def test_bootstrap_rejects_malformed_existing_ids(self):
        with self.assertRaises(InvalidRecordIDError):
            self.registry.bootstrap_existing_ids({
                **{key: [] for key in ENTITIES}, "leads": [{"Lead ID": "LEAD-01"}]
            })

    def test_bootstrap_rejects_incomplete_entity_snapshots(self):
        with self.assertRaises(ValueError):
            self.registry.bootstrap_existing_ids({"leads": []})
        self.assertEqual(self.registry.list_issued_ids("leads"), [])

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

    def test_concurrent_processes_share_one_transactional_counter(self):
        with ProcessPoolExecutor(max_workers=4) as executor:
            ids = list(executor.map(_reserve_in_separate_process, [str(self.database)] * 12))
        self.assertEqual(len(ids), len(set(ids)))
        sequences = sorted(int(value.split("-")[1]) for value in ids)
        self.assertEqual(sequences, list(range(1, 13)))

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
        self.assertEqual(set(context["reserved_ids"]), set(ENTITIES))
        self.assertEqual(context["reserved_ids"]["leads"], [reserved])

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

    def test_version_one_registry_upgrades_without_losing_issued_ids(self):
        legacy_path = Path(self.temp_dir.name) / "legacy.sqlite3"
        connection = sqlite3.connect(legacy_path)
        connection.executescript("""
            CREATE TABLE registry_meta (key TEXT PRIMARY KEY, value TEXT NOT NULL);
            INSERT INTO registry_meta(key,value) VALUES('schema_version','1');
            CREATE TABLE entity_counters (
                entity_key TEXT PRIMARY KEY,
                next_sequence INTEGER NOT NULL CHECK(next_sequence >= 1)
            );
            CREATE TABLE issued_ids (
                entity_key TEXT NOT NULL,
                record_id TEXT NOT NULL,
                sequence INTEGER NOT NULL CHECK(sequence >= 1),
                state TEXT NOT NULL CHECK(state IN ('reserved','issued','imported','abandoned')),
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY(entity_key, record_id),
                UNIQUE(entity_key, sequence)
            );
            INSERT INTO entity_counters(entity_key,next_sequence) VALUES('leads',8);
            INSERT INTO issued_ids(entity_key,record_id,sequence,state)
                VALUES('leads','LEAD-0007',7,'issued');
        """)
        connection.close()
        upgraded = SQLiteIDRegistry(legacy_path)
        self.assertEqual(upgraded.list_issued_ids("leads"), ["LEAD-0007"])
        self.assertEqual(upgraded.reserve_id("leads"), "LEAD-0008")
        self.assertEqual(upgraded.list_import_batch_ids(), [])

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




class TestIDRegistryWorkflowConnections(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.registry = SQLiteIDRegistry(Path(self.temp_dir.name) / "workflow_ids.sqlite3")

    @staticmethod
    def _empty_records():
        return {key: [] for key in ENTITIES}

    @staticmethod
    def _valid_lead(record_id, email=""):
        return {
            "Lead ID": record_id, "Date Added": "2026-04-01", "Lead Source": "Referral",
            "Status": "New", "Priority": "High", "Company": "Registry Test Ltd",
            "Email": email, "Last Updated Date": "2026-04-01",
        }

    def test_record_entry_reserves_fixed_id_validates_and_confirms_saved_record(self):
        draft = reserve_record_entry_id("leads", {
            "Date Added": "2026-04-01", "Lead Source": "Referral", "Status": "New",
            "Priority": "High", "Company": "Registry Test Ltd", "Last Updated Date": "2026-04-01",
        }, self.registry)
        self.assertEqual(draft["Lead ID"], "LEAD-0001")
        context = build_record_entry_validation_context(
            self._empty_records(), self.registry,
            reserved_entity="leads", reserved_record_id=draft["Lead ID"],
        )
        result = validate_record_entry("leads", draft, context=context)
        self.assertTrue(result.is_valid, result.errors)
        confirm_record_entry_saved("leads", draft, self.registry)
        self.assertEqual(self.registry.get_state("leads", "LEAD-0001"), "issued")
        self.assertEqual(self.registry.reserve_id("leads"), "LEAD-0002")

    def test_discarded_record_entry_reservation_is_retired_not_reused(self):
        draft = reserve_record_entry_id("customers", {"Customer Type": "Business"}, self.registry)
        abandon_record_entry_id("customers", draft, self.registry)
        self.assertEqual(self.registry.get_state("customers", "CUST-0001"), "abandoned")
        self.assertEqual(self.registry.reserve_id("customers"), "CUST-0002")

    def test_new_record_entry_cannot_supply_its_own_id(self):
        with self.assertRaises(ValueError):
            reserve_record_entry_id("leads", {"Lead ID": "LEAD-0999"}, self.registry)

    def test_manually_entered_new_id_is_accepted_when_unique(self):
        record = self._valid_lead("LEAD-0001")
        context = build_record_entry_validation_context(self._empty_records())
        result = validate_record_entry("leads", record, context=context)
        self.assertTrue(result.is_valid, result.errors)

    def test_update_does_not_require_a_permanent_registry(self):
        record = self._valid_lead("LEAD-0001")
        context = build_record_entry_validation_context(
            {**self._empty_records(), "leads": [record]}
        )
        result = validate_record_entry("leads", record, operation="update", context=context)
        self.assertTrue(result.is_valid, result.errors)

    def test_update_can_change_an_id_and_warns_about_old_references(self):
        record = self._valid_lead("LEAD-0001")
        deal = {"Deal ID": "DEAL-0001", "Lead ID": "LEAD-0001"}
        context = build_record_entry_validation_context(
            {**self._empty_records(), "leads": [record], "deals": [deal]}
        )
        changed = dict(record, **{"Lead ID": "LEAD-0002"})
        result = validate_record_entry(
            "leads", changed, operation="update", context=context,
            original_record_id="LEAD-0001",
        )
        self.assertTrue(result.is_valid, result.errors)
        self.assertIn("id_change_has_references", {issue.code for issue in result.warnings})

    def test_import_validation_context_comes_from_persistent_registry(self):
        context = build_import_validation_context(self._empty_records(), self.registry)
        self.assertEqual(set(context["records"]), set(ENTITIES))
        self.assertEqual(set(context["issued_ids"]), set(ENTITIES))
        self.assertEqual(context["import_batch_ids"], [])

    def test_confirmed_import_batch_registers_all_ids_atomically(self):
        records = {"leads": [self._valid_lead("LEAD-0020")]}
        batch = validate_import_batch(
            records, batch_id="BATCH-REG-001",
            context=build_import_validation_context(self._empty_records(), self.registry),
        )
        self.assertTrue(batch.ready_for_confirmation)
        self.assertEqual(register_validated_import_batch(batch, self.registry), 1)
        self.assertEqual(self.registry.get_state("leads", "LEAD-0020"), "imported")
        self.assertEqual(self.registry.reserve_id("leads"), "LEAD-0021")
        self.assertEqual(self.registry.list_import_batch_ids(), ["BATCH-REG-001"])

    def test_same_import_batch_retry_is_idempotent_and_changed_content_is_blocked(self):
        records = {"leads": [self._valid_lead("LEAD-0030")]}
        self.assertEqual(self.registry.register_imported_ids_batch("BATCH-REG-002", records), 1)
        self.assertEqual(self.registry.register_imported_ids_batch("batch-reg-002", records), 0)
        changed = {"leads": [dict(records["leads"][0], Company="Changed Ltd")]}
        with self.assertRaises(DuplicateBatchIDError):
            self.registry.register_imported_ids_batch("BATCH-REG-002", changed)
        self.assertEqual(self.registry.list_issued_ids("leads"), ["LEAD-0030"])

    def test_import_batch_registration_rolls_back_every_id_on_duplicate(self):
        self.registry.register_imported_id("leads", "LEAD-0041")
        records = {"leads": [
            self._valid_lead("LEAD-0040"),
            self._valid_lead("LEAD-0041"),
        ]}
        with self.assertRaises(DuplicateRecordIDError):
            self.registry.register_imported_ids_batch("BATCH-REG-003", records)
        self.assertEqual(self.registry.list_issued_ids("leads"), ["LEAD-0041"])
        self.assertEqual(self.registry.list_import_batch_ids(), [])

    def test_import_batch_duplicate_within_batch_rolls_back_every_id(self):
        record = self._valid_lead("LEAD-0050")
        with self.assertRaises(DuplicateRecordIDError):
            self.registry.register_imported_ids_batch(
                "BATCH-REG-004", {"leads": [record, dict(record)]}
            )
        self.assertEqual(self.registry.list_issued_ids("leads"), [])
        self.assertEqual(self.registry.list_import_batch_ids(), [])

    def test_import_adapter_requires_validation_and_warning_acknowledgement(self):
        record = self._valid_lead("LEAD-0060", email="not-an-email")
        context = build_import_validation_context(self._empty_records(), self.registry)
        unreviewed = validate_import_batch({"leads": [record]}, batch_id="BATCH-REG-005", context=context)
        with self.assertRaises(ValueError):
            register_validated_import_batch(unreviewed, self.registry)
        reviewed = validate_import_batch(
            {"leads": [record]}, batch_id="BATCH-REG-005", context=context,
            acknowledged_warning_rows=(("leads", 1),),
        )
        self.assertTrue(reviewed.ready_for_confirmation)
        self.assertEqual(register_validated_import_batch(reviewed, self.registry), 1)

    def test_import_adapter_allows_identical_registered_batch_retry(self):
        records = {"leads": [self._valid_lead("LEAD-0070")] }
        first = validate_import_batch(records, batch_id="BATCH-RETRY-001",
            context=build_import_validation_context(self._empty_records(), self.registry))
        self.assertTrue(first.ready_for_confirmation, first.batch_issues)
        self.assertEqual(register_validated_import_batch(first, self.registry), 1)
        retry = validate_import_batch(records, batch_id="batch-retry-001",
            context=build_import_validation_context(self._empty_records(), self.registry))
        self.assertTrue(retry.ready_for_confirmation, retry.batch_issues)
        self.assertEqual(register_validated_import_batch(retry, self.registry), 0)

    def test_import_adapter_rejects_changed_content_for_registered_batch(self):
        record = self._valid_lead("LEAD-0071")
        first = validate_import_batch({"leads": [record]}, batch_id="BATCH-RETRY-002",
            context=build_import_validation_context(self._empty_records(), self.registry))
        self.assertTrue(first.ready_for_confirmation, first.batch_issues)
        register_validated_import_batch(first, self.registry)
        changed = dict(record, Company="Changed Ltd")
        retry = validate_import_batch({"leads": [changed]}, batch_id="BATCH-RETRY-002",
            context=build_import_validation_context(self._empty_records(), self.registry))
        self.assertFalse(retry.ready_for_confirmation)
        self.assertIn("duplicate_batch_id_changed", {issue.code for issue in retry.batch_issues})

    def test_import_adapter_reconciles_identical_rows_already_written(self):
        record = self._valid_lead("LEAD-0072")
        first = validate_import_batch({"leads": [record]}, batch_id="BATCH-RETRY-003",
            context=build_import_validation_context(self._empty_records(), self.registry))
        self.assertTrue(first.ready_for_confirmation, first.batch_issues)
        register_validated_import_batch(first, self.registry)
        saved = self._empty_records()
        saved["leads"] = [dict(record)]
        retry = validate_import_batch({"leads": [record]}, batch_id="BATCH-RETRY-003",
            context=build_import_validation_context(saved, self.registry))
        self.assertTrue(retry.ready_for_confirmation, retry.batch_issues)
        self.assertEqual(register_validated_import_batch(retry, self.registry), 0)

    def test_import_adapter_flags_rows_changed_after_registration(self):
        record = self._valid_lead("LEAD-0073")
        first = validate_import_batch({"leads": [record]}, batch_id="BATCH-RETRY-004",
            context=build_import_validation_context(self._empty_records(), self.registry))
        self.assertTrue(first.ready_for_confirmation, first.batch_issues)
        register_validated_import_batch(first, self.registry)
        changed_saved = dict(record, Company="Changed after import Ltd")
        saved = self._empty_records()
        saved["leads"] = [changed_saved]
        retry = validate_import_batch({"leads": [record]}, batch_id="BATCH-RETRY-004",
            context=build_import_validation_context(saved, self.registry))
        self.assertFalse(retry.ready_for_confirmation)
        self.assertIn("import_retry_record_mismatch", {issue.code for issue in retry.batch_issues})

if __name__ == "__main__":
    unittest.main()
