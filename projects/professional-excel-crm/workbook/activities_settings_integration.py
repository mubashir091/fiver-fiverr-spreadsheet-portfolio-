"""Connect the Activities worksheet dropdowns to CRM Settings tables.

The workbook supplies active-option lists for convenience. The central service
must still validate every option, relationship and permission before saving.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


LIST_BINDINGS = {
    "ActivityTypeOptions": '=IFERROR(FILTER(tblActivityTypes[Display Name],tblActivityTypes[Active]="Yes"),"")',
    "ActivityStatusOptions": '=IFERROR(FILTER(tblActivityStatuses[Display Label],tblActivityStatuses[Active]="Yes"),"")',
    "ActivityDirectionOptions": '=IFERROR(FILTER(tblActivityDirections[Display Label],tblActivityDirections[Active]="Yes"),"")',
    "ActivityOutcomeOptions": '=IFERROR(FILTER(tblActivityOutcomes[Display Label],tblActivityOutcomes[Active]="Yes"),"")',
    "ActivityOwnerOptions": '=IFERROR(FILTER(tblOwners[Owner Name],tblOwners[Active Status]="Active"),"")',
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
    rule.prompt = "Options come from Settings. The central CRM service rechecks every selection when saving."
    ws.add_data_validation(rule)
    rule.add(target_range)
    return rule


def connect_activities_sheet_to_settings(
    workbook: Workbook, *, activities_result: dict, settings_result: dict
) -> dict:
    """Replace provisional Activity lists with live Settings-backed lists."""
    if "Settings" not in workbook.sheetnames or "Activities" not in workbook.sheetnames:
        raise ValueError("Settings and Activities must both exist in the same workbook.")
    required = {
        "tblActivityTypes", "tblActivityStatuses", "tblActivityDirections",
        "tblActivityOutcomes", "tblOwners",
    }
    tables = settings_result.get("tables", {})
    missing = sorted(required - set(tables))
    if missing:
        raise ValueError("Settings integration is missing required tables: " + ", ".join(missing) + ".")
    ws = activities_result.get("worksheet")
    if ws is None or ws.title != "Activities" or activities_result.get("table_name") != "tblActivities":
        raise ValueError("activities_result must reference the approved tblActivities worksheet.")
    quick = activities_result.get("quick_entry_cells")
    if not isinstance(quick, dict):
        raise ValueError("Activities worksheet must expose its quick-entry cell coordinates.")

    for name, formula in LIST_BINDINGS.items():
        if name in workbook.defined_names:
            del workbook.defined_names[name]
        workbook.defined_names.add(DefinedName(name, attr_text=formula))

    first, last = activities_result["first_data_row"], activities_result["last_data_row"]
    targets = {
        f"D{first}:D{last}", f"G{first}:G{last}", f"H{first}:H{last}",
        f"I{first}:I{last}", f"O{first}:O{last}",
        quick["Activity Type"], quick["Activity Status"], quick["Direction"],
        quick["Outcome"], quick["Activity Owner"],
    }
    _remove_list_validation(ws, targets)
    bindings = (
        (f"D{first}:D{last}", "ActivityTypeOptions", False),
        (f"G{first}:G{last}", "ActivityStatusOptions", False),
        (f"H{first}:H{last}", "ActivityDirectionOptions", True),
        (f"I{first}:I{last}", "ActivityOutcomeOptions", True),
        (f"O{first}:O{last}", "ActivityOwnerOptions", True),
        (quick["Activity Type"], "ActivityTypeOptions", True),
        (quick["Activity Status"], "ActivityStatusOptions", True),
        (quick["Direction"], "ActivityDirectionOptions", True),
        (quick["Outcome"], "ActivityOutcomeOptions", True),
        (quick["Activity Owner"], "ActivityOwnerOptions", True),
    )
    for target, name, allow_blank in bindings:
        _add_list_validation(ws, target, name, allow_blank=allow_blank)

    ws["A3"] = (
        "Settings-connected Activities: active Activity Types, Statuses, Directions, Outcomes and Owners "
        "come from the Settings tables. Lead, Customer, Deal and Task links still require central-service "
        "relationship validation; this workbook does not save records or update Last Contact Date."
    )
    ws["A3"].comment = None
    for field in ("Activity Type", "Activity Status", "Direction", "Outcome", "Activity Owner"):
        ws[quick[field]].comment = None

    note_row = activities_result.get("note_row")
    if note_row:
        ws.cell(note_row, 1).value = (
            "IMPLEMENTATION BOUNDARY: Activity dropdowns now read active Settings options. The central service "
            "must still validate workspace-scoped record links, owner authorization, permanent Activity IDs, "
            "warning acknowledgement and record persistence. Last Contact Date is calculated by the service "
            "from Completed activities whose configured Activity Type counts as contact; this workbook does not "
            "write Lead or Customer summaries."
        )
    return {
        "worksheet": ws,
        "defined_names": tuple(LIST_BINDINGS),
        "settings_tables": tuple(sorted(required)),
        "validation_ranges": tuple(target for target, _, _ in bindings),
    }
