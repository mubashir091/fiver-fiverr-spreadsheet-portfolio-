"""Shared record definitions for CRM data entities.

Sheet-specific column layouts will live in their corresponding sheets modules.
This file only defines cross-module identity and minimum required-field rules.
"""

from dataclasses import dataclass
from typing import Mapping

from config import ID_PREFIXES, RECORD_CAPACITIES


@dataclass(frozen=True)
class EntityDefinition:
    """Stable metadata shared by generators, validators, and tests."""

    key: str
    sheet_name: str
    id_header: str
    id_prefix: str
    capacity: int
    required_fields: tuple[str, ...]


ENTITY_DEFINITIONS: Mapping[str, EntityDefinition] = {
    "leads": EntityDefinition(
        key="leads",
        sheet_name="Leads",
        id_header="Lead ID",
        id_prefix=ID_PREFIXES["leads"],
        capacity=RECORD_CAPACITIES["leads"],
        required_fields=("Date Added", "Contact Name", "Lead Source", "Priority", "Lead Status"),
    ),
    "customers": EntityDefinition(
        key="customers",
        sheet_name="Customers",
        id_header="Customer ID",
        id_prefix=ID_PREFIXES["customers"],
        capacity=RECORD_CAPACITIES["customers"],
        required_fields=("Customer Since", "Customer Type", "Customer/Business Name", "Customer Source", "Customer Status"),
    ),
    "deals": EntityDefinition(
        key="deals",
        sheet_name="Deals & Pipeline",
        id_header="Deal ID",
        id_prefix=ID_PREFIXES["deals"],
        capacity=RECORD_CAPACITIES["deals"],
        required_fields=("Deal Name", "Date Created", "Deal Stage", "Deal Value"),
    ),
    "activities": EntityDefinition(
        key="activities",
        sheet_name="Activities",
        id_header="Activity ID",
        id_prefix=ID_PREFIXES["activities"],
        capacity=RECORD_CAPACITIES["activities"],
        required_fields=("Activity Date", "Activity Type", "Subject"),
    ),
    "tasks": EntityDefinition(
        key="tasks",
        sheet_name="Follow-ups & Tasks",
        id_header="Task ID",
        id_prefix=ID_PREFIXES["tasks"],
        capacity=RECORD_CAPACITIES["tasks"],
        required_fields=("Task Title", "Task Type", "Created Date", "Due Date", "Task Status"),
    ),
    "sales_targets": EntityDefinition(
        key="sales_targets",
        sheet_name="Sales Targets",
        id_header="Target ID",
        id_prefix=ID_PREFIXES["sales_targets"],
        capacity=RECORD_CAPACITIES["sales_targets"],
        required_fields=("Target Name", "Target Scope", "Period Type", "Start Date", "End Date"),
    ),
}


def get_entity_definition(entity_key: str) -> EntityDefinition:
    """Return an entity definition or raise a helpful KeyError."""

    try:
        return ENTITY_DEFINITIONS[entity_key]
    except KeyError as exc:
        valid = ", ".join(sorted(ENTITY_DEFINITIONS))
        raise KeyError(f"Unknown CRM entity {entity_key!r}. Choose one of: {valid}.") from exc
