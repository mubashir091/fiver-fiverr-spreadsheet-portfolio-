"""Connect Task type, status, priority and owner lists to CRM Settings.

The workbook supplies active-option dropdowns for convenience. The central
service remains responsible for workspace authorization and validation.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


LIST_BINDINGS = {
    "TaskTypeOptions": '=IFERROR(FILTER(tblTaskTypes[Display Name],tblTaskTypes[Active]="Yes"),"")',
    "TaskStatusOptions": '=IFERROR(FILTER(tblTaskStatuses[Display Label],tblTaskStatuses[Active]="Yes"),"")',
    "TaskPriorityOptions": '=IFERROR(FILTER(tblTaskPriorities[Display Label],tblTaskPriorities[Active]="Yes"),"")',
    "TaskOwnerOptions": '=IFERROR(FILTER(tblOwners[Owner Name],tblOwners[Active Status]="Active"),"")',
}


def _remove_list_validation(ws, target_ranges: set[str]) -> None:
    ws.data_validations.dataValidation = [
        rule for rule in ws.data_validations.dataValidation
        if not (rule.type == "list" and str(rule.sqref) in target_ranges)
    ]


def _add_list_validation(ws, target_range: str, defined_name: str, *, allow_blank=True):
    rule = DataValidation(type="list", formula1=f"={defined_name}", allow_blank=allow_blank)
    rule.showErrorMessage = True
    rule.errorTitle = "Choose a Settings option"
    rule.error = "Select an active option from the CRM Settings sheet."
    rule.showInputMessage = True
    rule.promptTitle = "Settings-backed selection"
    rule.prompt = "The central CRM service rechecks the selection when saving."
    ws.add_data_validation(rule)
    rule.add(target_range)
    return rule


def connect_tasks_sheet_to_settings(
    workbook: Workbook, *, tasks_result: dict, settings_result: dict
) -> dict:
    """Replace provisional Task dropdowns with active Settings-backed lists."""
    if "Settings" not in workbook.sheetnames or "Follow-ups & Tasks" not in workbook.sheetnames:
        raise ValueError("Settings and Follow-ups & Tasks must both exist in the same workbook.")
    required = {"tblTaskTypes", "tblTaskStatuses", "tblTaskPriorities", "tblOwners"}
    tables = settings_result.get("tables", {})
    missing = sorted(required - set(tables))
    if missing:
        raise ValueError("Settings integration is missing required tables: " + ", ".join(missing) + ".")
    ws = tasks_result.get("worksheet")
    if ws is None or ws.title != "Follow-ups & Tasks" or tasks_result.get("table_name") != "tblTasks":
        raise ValueError("tasks_result must reference the approved tblTasks worksheet.")
    quick = tasks_result.get("quick_entry_cells")
    if not isinstance(quick, dict):
        raise ValueError("Tasks worksheet must expose its quick-entry cell coordinates.")

    for name, formula in LIST_BINDINGS.items():
        if name in workbook.defined_names:
            del workbook.defined_names[name]
        workbook.defined_names.add(DefinedName(name, attr_text=formula))

    first, last = tasks_result["first_data_row"], tasks_result["last_data_row"]
    targets = {
        f"D{first}:D{last}", f"E{first}:E{last}", f"F{first}:F{last}",
        f"J{first}:J{last}",
        quick["Task Type"], quick["Task Status"], quick["Priority"], quick["Assigned To"],
    }
    _remove_list_validation(ws, targets)
    bindings = (
        (f"D{first}:D{last}", "TaskTypeOptions", False),
        (f"E{first}:E{last}", "TaskStatusOptions", False),
        (f"F{first}:F{last}", "TaskPriorityOptions", False),
        (f"J{first}:J{last}", "TaskOwnerOptions", True),
        (quick["Task Type"], "TaskTypeOptions", True),
        (quick["Task Status"], "TaskStatusOptions", True),
        (quick["Priority"], "TaskPriorityOptions", True),
        (quick["Assigned To"], "TaskOwnerOptions", True),
    )
    for target, name, allow_blank in bindings:
        _add_list_validation(ws, target, name, allow_blank=allow_blank)

    ws["A3"] = (
        "Settings-connected Tasks: active Task Types, Statuses, Priorities and Owners come from Settings. "
        "Lead, Customer, Deal and Completion Activity links use the CRM relationship lists in the combined workbook. "
        "The central service remains authoritative for workspace permissions and record validation."
    )
    ws["A3"].comment = None
    for field in ("Task Type", "Task Status", "Priority", "Assigned To"):
        ws[quick[field]].comment = None
    note_row = tasks_result.get("note_row")
    if note_row:
        ws.cell(note_row, 1).value = (
            "IMPLEMENTATION BOUNDARY: Task dropdowns read active Settings options. Relationship dropdowns are "
            "selection aids only; the central service must validate existing workspace-scoped records, consistent "
            "Lead/Customer/Deal/Activity links, Internal Action exceptions, IDs and completion back-links. This "
            "workbook does not allocate IDs, save records, update Next Follow-up Date summaries or send reminders."
        )
    return {
        "worksheet": ws,
        "defined_names": tuple(LIST_BINDINGS),
        "settings_tables": tuple(sorted(required)),
        "validation_ranges": tuple(target for target, _, _ in bindings),
    }
