"""Shared, specification-aligned definitions for CRM record entities.

This module describes approved worksheet columns and schema-level requirements.
Cross-record integrity and workflow execution belong in service/validation
layers; these definitions do not imply those workflows are implemented.
"""
from dataclasses import dataclass
from typing import Mapping
from config import ID_PREFIXES, RECORD_CAPACITIES


@dataclass(frozen=True)
class ConditionalRequirement:
    """Requirements or exclusions that apply when a record matches a condition.

    A rule is active when its field value is in when_values, is not in
    when_not_values, or the field is populated when when_present is true.
    """
    when_field: str
    required_fields: tuple[str, ...] = ()
    at_least_one_fields: tuple[str, ...] = ()
    forbidden_fields: tuple[str, ...] = ()
    when_values: tuple[str, ...] = ()
    when_not_values: tuple[str, ...] = ()
    when_present: bool = False


@dataclass(frozen=True)
class EntityDefinition:
    """Stable metadata shared by generators, validators, and tests."""
    key: str
    sheet_name: str
    id_header: str
    id_prefix: str
    capacity: int
    columns: tuple[str, ...]
    required_fields: tuple[str, ...]
    calculated_fields: tuple[str, ...] = ()
    system_managed_fields: tuple[str, ...] = ()
    multi_user_required_fields: tuple[str, ...] = ()
    at_least_one_groups: tuple[tuple[str, ...], ...] = ()
    conditional_requirements: tuple[ConditionalRequirement, ...] = ()


ENTITY_DEFINITIONS: Mapping[str, EntityDefinition] = {
    "leads": EntityDefinition(
        key="leads", sheet_name="Leads", id_header="Lead ID",
        id_prefix=ID_PREFIXES["leads"], capacity=RECORD_CAPACITIES["leads"],
        columns=("Lead ID", "Date Added", "First Name", "Last Name", "Job Title", "Company",
                 "Email", "Phone", "Website", "Lead Source", "Lead Owner", "Status", "Priority",
                 "Estimated Value", "Qualification Notes", "Last Contact Date",
                 "Next Follow-up Date", "Customer ID", "Conversion Date", "Lost Reason",
                 "Last Updated Date"),
        required_fields=("Lead ID", "Date Added", "Lead Source", "Status", "Priority", "Last Updated Date"),
        calculated_fields=("Last Contact Date", "Next Follow-up Date"),
        system_managed_fields=("Lead ID", "Last Updated Date"),
        at_least_one_groups=(("First Name", "Last Name", "Company"),),
        conditional_requirements=(
            ConditionalRequirement(
                "Status", required_fields=("Lost Reason",),
                forbidden_fields=("Customer ID", "Conversion Date"), when_values=("Lost",)
            ),
            ConditionalRequirement(
                "Status", required_fields=("Customer ID", "Conversion Date"),
                forbidden_fields=("Lost Reason",), when_values=("Converted",)
            ),
            ConditionalRequirement(
                "Status", forbidden_fields=("Customer ID", "Conversion Date"),
                when_not_values=("Converted",)
            ),
            ConditionalRequirement(
                "Status", forbidden_fields=("Lost Reason",), when_not_values=("Lost",)
            ),
        ),
    ),
    "customers": EntityDefinition(
        key="customers", sheet_name="Customers", id_header="Customer ID",
        id_prefix=ID_PREFIXES["customers"], capacity=RECORD_CAPACITIES["customers"],
        columns=("Customer ID", "Date Added", "Origin Lead ID", "First Name", "Last Name", "Job Title",
                 "Company", "Customer Type", "Email", "Phone", "Website", "Customer Since",
                 "Customer Status", "Customer Owner", "Last Contact Date", "Next Follow-up Date",
                 "Customer Notes", "Last Updated Date"),
        required_fields=("Customer ID", "Date Added", "Customer Type", "Customer Since",
                         "Customer Status", "Last Updated Date"),
        calculated_fields=("Last Contact Date", "Next Follow-up Date"),
        system_managed_fields=("Customer ID", "Last Updated Date"),
        conditional_requirements=(
            ConditionalRequirement("Customer Type", required_fields=("Company",), when_values=("Business",)),
            ConditionalRequirement("Customer Type", at_least_one_fields=("First Name", "Last Name"),
                                   when_values=("Individual",)),
        ),
    ),
    "contacts": EntityDefinition(
        key="contacts", sheet_name="Contacts", id_header="Contact ID",
        id_prefix=ID_PREFIXES["contacts"], capacity=RECORD_CAPACITIES["contacts"],
        columns=("Contact ID", "Customer ID", "First Name", "Last Name", "Job Title",
                 "Email", "Phone", "Website"),
        required_fields=("Contact ID", "Customer ID"),
        at_least_one_groups=(("First Name", "Last Name"),),
        system_managed_fields=("Contact ID",),
    ),
    "deals": EntityDefinition(
        key="deals", sheet_name="Deals & Pipeline", id_header="Deal ID",
        id_prefix=ID_PREFIXES["deals"], capacity=RECORD_CAPACITIES["deals"],
        columns=("Deal ID", "Deal Name", "Deal Description", "Lead ID", "Customer ID", "Date Created",
                 "Deal Owner", "Deal Stage", "Stage Probability", "Deal Value", "Weighted Forecast Value",
                 "Expected Close Date", "Actual Close Date", "Lost Reason", "Next Step", "Last Updated Date"),
        required_fields=("Deal ID", "Deal Name", "Date Created", "Deal Stage", "Deal Value", "Last Updated Date"),
        calculated_fields=("Stage Probability", "Weighted Forecast Value"),
        system_managed_fields=("Deal ID", "Last Updated Date"),
        at_least_one_groups=(("Lead ID", "Customer ID"),),
        conditional_requirements=(
            ConditionalRequirement(
                "Deal Stage", required_fields=("Expected Close Date",),
                forbidden_fields=("Actual Close Date", "Lost Reason"),
                when_not_values=("Closed Won", "Closed Lost")
            ),
            ConditionalRequirement(
                "Deal Stage", required_fields=("Actual Close Date",),
                forbidden_fields=("Lost Reason",), when_values=("Closed Won",)
            ),
            ConditionalRequirement(
                "Deal Stage", required_fields=("Actual Close Date", "Lost Reason"),
                when_values=("Closed Lost",)
            ),
        ),
    ),
    "activities": EntityDefinition(
        key="activities", sheet_name="Activities", id_header="Activity ID",
        id_prefix=ID_PREFIXES["activities"], capacity=RECORD_CAPACITIES["activities"],
        columns=("Activity ID", "Activity Date", "Activity Time", "Activity Type", "Subject",
                 "Activity Details", "Activity Status", "Direction", "Outcome", "Lead ID", "Customer ID",
                 "Deal ID", "Task ID", "Contact ID", "Activity Owner", "Duration (Minutes)",
                 "Created Date", "Last Updated Date"),
        required_fields=("Activity ID", "Activity Date", "Activity Type", "Subject", "Activity Status",
                         "Created Date", "Last Updated Date"),
        system_managed_fields=("Activity ID", "Created Date", "Last Updated Date"),
        at_least_one_groups=(("Lead ID", "Customer ID", "Deal ID", "Contact ID"),),
    ),
    "tasks": EntityDefinition(
        key="tasks", sheet_name="Follow-ups & Tasks", id_header="Task ID",
        id_prefix=ID_PREFIXES["tasks"], capacity=RECORD_CAPACITIES["tasks"],
        columns=("Task ID", "Task Title", "Task Details", "Task Type", "Task Status", "Priority",
                 "Created Date", "Due Date", "Due Time", "Assigned To", "Lead ID", "Customer ID",
                 "Deal ID", "Completion Activity ID", "Last Completed Date", "Completion Notes",
                 "Reminder Date", "Last Updated Date"),
        required_fields=("Task ID", "Task Title", "Task Type", "Task Status", "Priority",
                         "Created Date", "Last Updated Date"),
        system_managed_fields=("Task ID", "Created Date", "Last Updated Date", "Last Completed Date"),
        conditional_requirements=(
            ConditionalRequirement("Task Type", at_least_one_fields=("Lead ID", "Customer ID", "Deal ID"),
                                   when_not_values=("Internal Action",)),
            ConditionalRequirement("Due Time", required_fields=("Due Date",), when_present=True),
        ),
    ),
    "sales_targets": EntityDefinition(
        key="sales_targets", sheet_name="Sales Targets", id_header="Target ID",
        id_prefix=ID_PREFIXES["sales_targets"], capacity=RECORD_CAPACITIES["sales_targets"],
        columns=("Target ID", "Target Name", "Target Owner", "Target Scope", "Period Type",
                 "Period Start Date", "Period End Date", "Sales Target", "Won Deals Target",
                 "Actual Won Sales", "Actual Won Deals", "Sales Achievement %",
                 "Remaining Sales Target", "Remaining Deals Target", "Target Status", "Last Updated Date"),
        required_fields=("Target ID", "Target Name", "Target Owner", "Target Scope", "Period Type",
                         "Period Start Date", "Period End Date", "Sales Target", "Last Updated Date"),
        calculated_fields=("Actual Won Sales", "Actual Won Deals", "Sales Achievement %",
                           "Remaining Sales Target", "Remaining Deals Target", "Target Status"),
        system_managed_fields=("Target ID", "Last Updated Date"),
    ),
}


def get_entity_definition(entity_key: str) -> EntityDefinition:
    """Return an entity definition or raise a helpful KeyError."""
    try:
        return ENTITY_DEFINITIONS[entity_key]
    except KeyError as exc:
        valid = ", ".join(sorted(ENTITY_DEFINITIONS))
        raise KeyError(f"Unknown CRM entity {entity_key!r}. Choose one of: {valid}.") from exc
