"""Connect Activities and Tasks relationship fields to live CRM record tables.

These workbook dropdowns make existing IDs selectable. They are not an
authorization boundary: the shared central validation service must still
verify workspace ownership, record existence and cross-record consistency.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


RELATIONSHIP_LISTS = {
    "LeadIDOptions": '=IFERROR(FILTER(tblLeads[Lead ID],tblLeads[Lead ID]<>""),"")',
    "CustomerIDOptions": '=IFERROR(FILTER(tblCustomers[Customer ID],tblCustomers[Customer ID]<>""),"")',
    "DealIDOptions": '=IFERROR(FILTER(tblDeals[Deal ID],tblDeals[Deal ID]<>""),"")',
    "TaskIDOptions": '=IFERROR(FILTER(tblTasks[Task ID],tblTasks[Task ID]<>""),"")',
    "ActivityIDOptions": '=IFERROR(FILTER(tblActivities[Activity ID],tblActivities[Activity ID]<>""),"")',
}


def _replace_validation(ws, target_ranges: set[str]) -> None:
    """Remove only the old group-link rules that overlap the new dropdowns."""
    ws.data_validations.dataValidation = [
        rule for rule in ws.data_validations.dataValidation
        if not (rule.type == "custom" and str(rule.sqref) in target_ranges)
    ]


def _add_relationship_list(ws, target_range: str, defined_name: str) -> DataValidation:
    rule = DataValidation(type="list", formula1=f"={defined_name}", allow_blank=True)
    rule.showErrorMessage = True
    rule.errorTitle = "Choose an existing CRM record"
    rule.error = "Select an existing ID from the related CRM register."
    rule.showInputMessage = True
    rule.promptTitle = "CRM relationship"
    rule.prompt = (
        "Choose an existing record ID. The central CRM service rechecks workspace "
        "ownership and relationship consistency when saving."
    )
    ws.add_data_validation(rule)
    rule.add(target_range)
    return rule


def connect_activity_task_relationships(
    workbook: Workbook,
    *,
    leads_result: dict,
    customers_result: dict,
    deals_result: dict,
    activities_result: dict,
    tasks_result: dict,
) -> dict:
    """Add dynamic ID dropdowns to the Activity and Task relationship fields."""
    expected = {
        "leads_result": ("Leads", "tblLeads", leads_result),
        "customers_result": ("Customers", "tblCustomers", customers_result),
        "deals_result": ("Deals & Pipeline", "tblDeals", deals_result),
        "activities_result": ("Activities", "tblActivities", activities_result),
        "tasks_result": ("Follow-ups & Tasks", "tblTasks", tasks_result),
    }
    for key, (sheet_name, table_name, result) in expected.items():
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"{sheet_name} worksheet is required for relationship dropdowns.")
        ws = result.get("worksheet")
        if ws is None or ws.title != sheet_name or result.get("table_name") != table_name:
            raise ValueError(f"{key} must reference the approved {table_name} worksheet.")

    for name, formula in RELATIONSHIP_LISTS.items():
        if name in workbook.defined_names:
            del workbook.defined_names[name]
        workbook.defined_names.add(DefinedName(name, attr_text=formula))

    activity_ws = activities_result["worksheet"]
    task_ws = tasks_result["worksheet"]
    activity_first, activity_last = (
        activities_result["first_data_row"], activities_result["last_data_row"]
    )
    task_first, task_last = tasks_result["first_data_row"], tasks_result["last_data_row"]
    activity_quick = activities_result["quick_entry_cells"]
    task_quick = tasks_result["quick_entry_cells"]

    activity_targets = {
        f"J{activity_first}:L{activity_last}",
        f"J{activity_first}:J{activity_last}",
        f"K{activity_first}:K{activity_last}",
        f"L{activity_first}:L{activity_last}",
        f"M{activity_first}:M{activity_last}",
        activity_quick["Lead ID"], activity_quick["Customer ID"],
        activity_quick["Deal ID"], activity_quick["Task ID"],
    }
    task_targets = {
        f"K{task_first}:M{task_last}",
        f"K{task_first}:K{task_last}",
        f"L{task_first}:L{task_last}",
        f"M{task_first}:M{task_last}",
        f"N{task_first}:N{task_last}",
        task_quick["Lead ID"], task_quick["Customer ID"],
        task_quick["Deal ID"], task_quick["Completion Activity ID"],
    }
    _replace_validation(activity_ws, activity_targets)
    _replace_validation(task_ws, task_targets)

    bindings = (
        (activity_ws, f"J{activity_first}:J{activity_last}", "LeadIDOptions"),
        (activity_ws, f"K{activity_first}:K{activity_last}", "CustomerIDOptions"),
        (activity_ws, f"L{activity_first}:L{activity_last}", "DealIDOptions"),
        (activity_ws, f"M{activity_first}:M{activity_last}", "TaskIDOptions"),
        (activity_ws, activity_quick["Lead ID"], "LeadIDOptions"),
        (activity_ws, activity_quick["Customer ID"], "CustomerIDOptions"),
        (activity_ws, activity_quick["Deal ID"], "DealIDOptions"),
        (activity_ws, activity_quick["Task ID"], "TaskIDOptions"),
        (task_ws, f"K{task_first}:K{task_last}", "LeadIDOptions"),
        (task_ws, f"L{task_first}:L{task_last}", "CustomerIDOptions"),
        (task_ws, f"M{task_first}:M{task_last}", "DealIDOptions"),
        (task_ws, f"N{task_first}:N{task_last}", "ActivityIDOptions"),
        (task_ws, task_quick["Lead ID"], "LeadIDOptions"),
        (task_ws, task_quick["Customer ID"], "CustomerIDOptions"),
        (task_ws, task_quick["Deal ID"], "DealIDOptions"),
        (task_ws, task_quick["Completion Activity ID"], "ActivityIDOptions"),
    )
    for ws, target, name in bindings:
        _add_relationship_list(ws, target, name)

    activity_ws["A3"] = (
        "Activities relationship dropdowns use existing Lead, Customer, Deal and Task IDs. "
        "The central CRM service still enforces the required primary CRM link and checks all "
        "supplied relationships for workspace and record consistency."
    )
    activity_ws["A3"].comment = None
    task_ws["A3"] = (
        "Tasks relationship dropdowns use existing Lead, Customer, Deal and Activity IDs. "
        "Internal Action may be unlinked; other Task Types require a valid CRM record. "
        "The central CRM service enforces this rule and checks all supplied relationships."
    )
    task_ws["A3"].comment = None

    for result, ws in ((activities_result, activity_ws), (tasks_result, task_ws)):
        note_row = result.get("note_row")
        if note_row:
            ws.cell(note_row, 1).value = (
                "IMPLEMENTATION BOUNDARY: Relationship dropdowns are convenience selectors sourced from the "
                "current CRM register tables. They do not prove workspace authorization or cross-record consistency. "
                "The central service must validate every populated ID, the Activity primary-link requirement, "
                "the Task Internal Action exception, Deal/Lead/Customer agreement and Activity/Task completion "
                "back-links before saving. This workbook does not persist records or update summary dates."
            )
    return {
        "defined_names": tuple(RELATIONSHIP_LISTS),
        "activity_validation_ranges": tuple(
            target for ws, target, _ in bindings if ws is activity_ws
        ),
        "task_validation_ranges": tuple(
            target for ws, target, _ in bindings if ws is task_ws
        ),
        "relationship_validation_count": len(bindings),
    }
