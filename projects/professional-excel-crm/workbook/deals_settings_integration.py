"""Connect the Deals worksheet UI to the structured Settings tables.

Requires Settings and Deals to be built in the same workbook. The formulas and
dropdowns are Excel-first; the central service must still validate every
selection before saving because workbook validation can be bypassed.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


LIST_BINDINGS = {
    "DealStageOptions": '=IFERROR(FILTER(tblDealStages[Stage Name],tblDealStages[Active]="Yes"),"")',
    "DealOwnerOptions": '=IFERROR(FILTER(tblOwners[Owner Name],tblOwners[Active Status]="Active"),"")',
    "DealLostReasonOptions": '=IFERROR(FILTER(tblDealLostReasons[Display Label],tblDealLostReasons[Active]="Yes"),"")',
}


def _remove_list_validation(ws, target_ranges: set[str]) -> None:
    kept = []
    for rule in ws.data_validations.dataValidation:
        if rule.type == "list" and str(rule.sqref) in target_ranges:
            continue
        kept.append(rule)
    ws.data_validations.dataValidation = kept


def _add_list_validation(ws, target_range: str, defined_name: str, *, allow_blank: bool = True) -> None:
    rule = DataValidation(
        type="list",
        formula1=f"={defined_name}",
        allow_blank=allow_blank,
    )
    rule.showErrorMessage = True
    rule.errorTitle = "Choose a Settings option"
    rule.error = "Select an active option from the CRM Settings sheet."
    rule.showInputMessage = True
    rule.promptTitle = "Settings-backed selection"
    rule.prompt = "This list is supplied by the Settings tables. The central CRM service rechecks it when saving."
    ws.add_data_validation(rule)
    rule.add(target_range)


def connect_deals_sheet_to_settings(
    workbook: Workbook,
    *,
    deals_result: dict,
    settings_result: dict,
) -> dict:
    """Replace provisional Deal dropdowns and populate Settings-driven formulas."""
    if "Settings" not in workbook.sheetnames or "Deals & Pipeline" not in workbook.sheetnames:
        raise ValueError("Settings and Deals & Pipeline must both exist in the same workbook.")
    settings_tables = settings_result.get("tables", {})
    required_tables = {"tblDealStages", "tblOwners", "tblDealLostReasons"}
    missing = sorted(required_tables - set(settings_tables))
    if missing:
        raise ValueError("Settings integration is missing required tables: " + ", ".join(missing) + ".")
    ws = deals_result.get("worksheet")
    if ws is None or ws.title != "Deals & Pipeline":
        raise ValueError("deals_result must reference the Deals & Pipeline worksheet.")
    if deals_result.get("table_name") != "tblDeals":
        raise ValueError("Deals worksheet must use the approved tblDeals table.")

    for name, formula in LIST_BINDINGS.items():
        if name in workbook.defined_names:
            del workbook.defined_names[name]
        workbook.defined_names.add(DefinedName(name, attr_text=formula))

    first = deals_result["first_data_row"]
    last = deals_result["last_data_row"]
    stage_header, stage_first, stage_last = settings_tables["tblDealStages"]
    quick = deals_result["quick_entry_cells"]
    stage_range = f"H{first}:H{last}"
    owner_range = f"G{first}:G{last}"
    lost_range = f"N{first}:N{last}"
    quick_stage = quick["Deal Stage"]
    quick_owner = quick["Deal Owner"]

    _remove_list_validation(ws, {stage_range, lost_range, quick_stage})
    _add_list_validation(ws, stage_range, "DealStageOptions", allow_blank=False)
    _add_list_validation(ws, lost_range, "DealLostReasonOptions")
    _add_list_validation(ws, owner_range, "DealOwnerOptions")
    _add_list_validation(ws, quick_stage, "DealStageOptions", allow_blank=False)
    _add_list_validation(ws, quick_owner, "DealOwnerOptions")

    stage_name_range = f"Settings!$B${stage_first}:$B${stage_last}"
    stage_probability_range = f"Settings!$C${stage_first}:$C${stage_last}"
    for row in range(first, last + 1):
        ws.cell(row, 9).value = (
            f'=IFERROR(INDEX({stage_probability_range},'
            f'MATCH(H{row},{stage_name_range},0)),"")'
        )
        ws.cell(row, 11).value = (
            f'=IF(OR(J{row}="",I{row}=""),"",J{row}*I{row})'
        )
        ws.cell(row, 9).protection = ws.cell(row, 9).protection.copy(locked=True)
        ws.cell(row, 11).protection = ws.cell(row, 11).protection.copy(locked=True)

    ws["A3"] = (
        "Settings-connected Deal worksheet: active Stage, Owner and Lost Reason lists come from the Settings tables. "
        "Stage Probability and Weighted Forecast Value calculate from Settings. The central CRM service must still "
        "validate relationships, permissions and closure history before saving."
    )
    ws["A3"].comment = None
    ws[quick_stage].comment = None
    ws[quick_owner].comment = None

    if deals_result.get("note_row"):
        note = ws.cell(deals_result["note_row"], 1)
        note.value = (
            "IMPLEMENTATION BOUNDARY: This workbook now reads Deal Stages, probabilities, Owners and Lost Reasons "
            "from Settings. Stage Probability and Weighted Forecast Value are workbook formulas. The central service "
            "must revalidate active options, workspace-scoped Lead/Customer links, permanent IDs and closure attribution. "
            "This workbook does not persist records or closure snapshots to the central database."
        )
    return {
        "worksheet": ws,
        "stage_validation_ranges": (stage_range, quick_stage),
        "owner_validation_ranges": (owner_range, quick_owner),
        "lost_reason_validation_range": lost_range,
        "formula_rows": (first, last),
        "defined_names": tuple(LIST_BINDINGS),
        "settings_tables": tuple(sorted(required_tables)),
    }
