"""Unit tests for CRM configuration, IDs, schema, and validation."""

import unittest

from config import ID_PREFIXES, RECORD_CAPACITIES
from core.ids import (
    find_duplicate_ids,
    format_record_id,
    generate_id_pool,
    next_record_id,
    validate_id_pool,
)
from core.validation import (
    find_duplicate_values,
    normalize_email,
    normalize_phone,
    validate_choice,
    validate_email_format,
    validate_non_negative_number,
    validate_required_fields,
)
from schema import ENTITY_DEFINITIONS, get_entity_definition


class TestCRMConfigurationAndSchema(unittest.TestCase):
    def test_all_entities_have_matching_capacity_and_prefix(self):
        self.assertEqual(set(ENTITY_DEFINITIONS), set(ID_PREFIXES))
        self.assertTrue(set(ENTITY_DEFINITIONS).issubset(RECORD_CAPACITIES))
        for key, definition in ENTITY_DEFINITIONS.items():
            self.assertEqual(definition.capacity, RECORD_CAPACITIES[key])
            self.assertEqual(definition.id_prefix, ID_PREFIXES[key])

    def test_unknown_entity_has_helpful_error(self):
        with self.assertRaisesRegex(KeyError, "Unknown CRM entity"):
            get_entity_definition("companies")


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
            {"Contact Name": "  ", "Lead Source": "Referral"},
            ("Contact Name", "Lead Source"),
        )
        self.assertEqual([issue.field for issue in issues], ["Contact Name"])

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
