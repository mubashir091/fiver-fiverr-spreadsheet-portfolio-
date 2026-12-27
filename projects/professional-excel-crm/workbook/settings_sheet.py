"""Build the single-sheet, macro-free CRM Settings worksheet.

This is a workbook presentation scaffold. It does not persist central Settings,
issue permanent IDs, log edits automatically, migrate currency values, or sync
configuration to the production API.
"""
from __future__ import annotations

from copy import copy
from typing import Any, Mapping, Sequence

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

from template.design_system import (
    PALETTE,
    add_table,
    section_heading,
    style_header,
    style_input_cell,
    style_note,
    title_block,
)

YES_NO = '"Yes,No"'
ACTIVE_STATES = '"Active,Inactive"'
NAV_ITEMS = (
    ("General Workbook Settings", "general"),
    ("Lead Settings", "leads"),
    ("Customer Settings", "customers"),
    ("Deal & Pipeline Settings", "deals"),
    ("Activity Settings", "activities"),
    ("Tasks & Follow-up Settings", "tasks"),
    ("Owners & Teams", "owners"),
    ("Sales Target Settings", "targets"),
    ("ID & Record Management", "ids"),
    ("Customization & Configuration", "customization"),
)


def _rows(items: Sequence[tuple[Any, ...]]) -> list[tuple[Any, ...]]:
    return list(items) if items else [tuple()]


def _table(
    ws,
    *,
    name: str,
    title: str,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    editable_columns: Sequence[str] = (),
    locked_columns: Sequence[str] = (),
    note: str | None = None,
    start_row: int,
    style: str = "TableStyleMedium2",
) -> tuple[int, int, int]:
    """Write one distinct structured table and return its bounds."""
    section_heading(ws, start_row, 1, 8, title)
    if note:
        note_cell = ws.cell(start_row + 1, 1, note)
        ws.merge_cells(start_row=start_row + 1, start_column=1,
                       end_row=start_row + 1, end_column=8)
        style_note(note_cell)
        header_row = start_row + 2
    else:
        header_row = start_row + 1

    for col, header in enumerate(headers, 1):
        cell = ws.cell(header_row, col, header)
        style_header(cell)
    data_rows = _rows(rows)
    for row_index, values in enumerate(data_rows, header_row + 1):
        for col, header in enumerate(headers, 1):
            value = values[col - 1] if col <= len(values) else None
            cell = ws.cell(row_index, col, value)
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            alignment.vertical = "center"
            cell.alignment = alignment
            if header in editable_columns:
                style_input_cell(cell)
                cell.protection = cell.protection.copy(locked=False)
            elif header in locked_columns:
                cell.protection = cell.protection.copy(locked=True)
            else:
                # Blank data-entry cells remain visibly editable unless their
                # column is explicitly a stable/system-managed identifier.
                if value is None:
                    style_input_cell(cell)
                    cell.protection = cell.protection.copy(locked=False)
                else:
                    cell.protection = cell.protection.copy(locked=True)
    widths = (22, 24, 18, 34, 30, 24, 30, 24)
    for row_index, values in enumerate(data_rows, header_row + 1):
        estimated_lines = 1
        for col, value in enumerate(values, 1):
            if value is None:
                continue
            width = widths[col - 1] if col <= len(widths) else 20
            estimated_lines = max(estimated_lines, (len(str(value)) + width - 1) // width)
        ws.row_dimensions[row_index].height = min(42, max(15, estimated_lines * 10.5))

    last_row = header_row + len(data_rows)
    last_col = len(headers)
    ref = f"A{header_row}:{get_column_letter(last_col)}{last_row}"
    add_table(ws, name, ref, style_name=style)
    ws.row_dimensions[header_row].height = 30
    return header_row, header_row + 1, last_row


def _add_validation(ws, cell_range: str, formula: str, *, kind="list",
                    operator=None, formula2=None):
    kwargs = {"type": kind, "formula1": formula, "allow_blank": True}
    if operator:
        kwargs["operator"] = operator
    if formula2 is not None:
        kwargs["formula2"] = formula2
    validation = DataValidation(**kwargs)
    validation.errorTitle = "Invalid setting"
    validation.error = "Choose a value allowed by this Settings field."
    validation.showErrorMessage = True
    validation.promptTitle = "Settings guidance"
    validation.prompt = "Edit only the highlighted client-editable cells."
    validation.showInputMessage = True
    ws.add_data_validation(validation)
    validation.add(cell_range)
    return validation


def build_settings_sheet(
    workbook: Workbook,
    *,
    business_settings: Mapping[str, Any] | None = None,
    workbook_version: str = "0.1.0",
):
    """Add the approved Settings sheet to an existing workbook.

    Raises rather than overwriting an existing Settings sheet. The function
    creates no other worksheet and returns section/table coordinates.
    """
    if "Settings" in workbook.sheetnames:
        raise ValueError("Workbook already contains a Settings worksheet; refusing to overwrite it.")

    values = {
        "business_name": "",
        "currency_code": "USD",
        "currency_symbol": "$",
        "currency_decimal_places": 2,
        "date_format": "dd-mmm-yyyy",
        "default_report_period": "Current Month",
    }
    values.update(dict(business_settings or {}))
    ws = workbook.create_sheet("Settings")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = PALETTE["teal"]
    title_block(
        ws, "CRM SETTINGS", "Configure business options carefully. Stable keys and system records are protected.",
        8,
    )
    ws.merge_cells("A3:H3")
    ws["A3"] = (
        "Yellow cells are client-editable. Stable keys and technical metadata are protected. "
        "Changing currency does not convert historical amounts."
    )
    style_note(ws["A3"], emphasis=True)

    nav_rows = {}
    for index, (label, key) in enumerate(NAV_ITEMS):
        row = 5 + index // 2
        col = 1 if index % 2 == 0 else 5
        cell = ws.cell(row, col, label)
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 3)
        cell.hyperlink = f"#'Settings'!A{key}"
        cell.style = "Hyperlink"
        cell.fill = copy(ws["A3"].fill)
        cell.alignment = ws["A3"].alignment.copy(horizontal="left", vertical="center")
        nav_rows[key] = row
    ws.row_dimensions[9].height = 22
    ws.row_dimensions[10].height = 8

    row = 11
    sections: dict[str, int] = {}
    tables: dict[str, tuple[int, int, int]] = {}

    def begin(key: str, title: str):
        nonlocal row
        sections[key] = row
        section_heading(ws, row, 1, 8, title)
        row += 2

    def add(key: str, title: str, headers: Sequence[str], data: Sequence[Sequence[Any]],
            *, editable=(), locked=(), note=None, table_style="TableStyleMedium2"):
        nonlocal row
        bounds = _table(
            ws, name=key, title=title, headers=headers, rows=data,
            editable_columns=editable, locked_columns=locked, note=note,
            start_row=row, style=table_style,
        )
        tables[key] = bounds
        row = bounds[2] + 2

    # 1. General Workbook Settings
    begin("general", "1. GENERAL WORKBOOK SETTINGS")
    general_rows = [
        ("business_name", "Business Name", values["business_name"], "Shown in supported workbook headings and reports.", "Client editable"),
        ("currency_code", "Reporting Currency Code", values["currency_code"], "Single workbook-wide currency code; authoritative currency identity.", "Locked until controlled migration is implemented"),
        ("currency_symbol", "Currency Symbol", values["currency_symbol"], "Display aid only; not a substitute for the currency code.", "Client editable"),
        ("currency_decimal_places", "Currency Decimal Places", values["currency_decimal_places"], "Supported display precision: 0 to 4.", "Client editable"),
        ("date_format", "Date Display Format", values["date_format"], "Presentation only; does not reinterpret stored or imported dates.", "Client editable"),
        ("default_report_period", "Default Report Period", values["default_report_period"], "Initial Reports period only; users may select another supported period.", "Client editable"),
        ("workbook_version", "Workbook Version", workbook_version, "System-maintained version of the generated CRM package.", "System managed"),
    ]
    add("tblGeneralSettings", "General Workbook Settings", 
        ("Setting Key", "Setting", "Value", "Description", "Control"),
        general_rows, editable=("Value",), locked=("Setting Key", "Setting", "Description", "Control"),
        note="Reporting currency changes must be reviewed; this sheet does not perform a currency migration.")
    general_bounds = tables["tblGeneralSettings"]
    general_first = general_bounds[1]
    # Keep currency locked until a controlled migration path can protect
    # existing monetary values; do not expose a misleading partial currency list.
    ws.cell(general_first + 1, 3).protection = ws.cell(general_first + 1, 3).protection.copy(locked=True)
    ws.cell(general_first + 6, 3).protection = ws.cell(general_first + 6, 3).protection.copy(locked=True)
    _add_validation(ws, f"C{general_first + 3}:C{general_first + 3}", "0", kind="whole", operator="between", formula2="4")
    _add_validation(ws, f"C{general_first + 4}:C{general_first + 4}", '"dd-mmm-yyyy,dd/mm/yyyy,mm/dd/yyyy,yyyy-mm-dd"')
    _add_validation(ws, f"C{general_first + 5}:C{general_first + 5}", '"Current Month,Previous Month,Current Quarter,Previous Quarter,Current Year,Previous Year"')

    # 2. Lead Settings
    begin("leads", "2. LEAD SETTINGS")
    add("tblLeadSources", "Lead Sources",
        ("Option Key", "Display Label", "Active", "Display Order", "Description"),
        (("website", "Website", "Yes", 1, ""), ("referral", "Referral", "Yes", 2, ""),
         ("social_media", "Social Media", "Yes", 3, ""), ("email", "Email", "Yes", 4, ""),
         ("phone", "Phone", "Yes", 5, ""), ("event", "Event", "Yes", 6, ""),
         ("other", "Other", "Yes", 7, "")),
        editable=("Display Label", "Active", "Display Order", "Description"),
        locked=("Option Key",))
    add("tblLeadStatuses", "Lead Statuses",
        ("Option Key", "Display Label", "Active", "Display Order"),
        tuple((key, label, "Yes", i) for i, (key, label) in enumerate(
            (("new", "New"), ("contacted", "Contacted"), ("qualified", "Qualified"),
             ("unqualified", "Unqualified"), ("converted", "Converted"), ("lost", "Lost")), 1)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"),
        note="Required semantic states remain active; labels may change, but meanings cannot.")
    add("tblLeadPriorities", "Lead Priorities",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("high", "High", "Yes", 1), ("medium", "Medium", "Yes", 2), ("low", "Low", "Yes", 3)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"))
    add("tblLeadLostReasons", "Lead Lost Reasons",
        ("Option Key", "Display Label", "Active", "Display Order", "Notes Required"),
        (("other", "Other", "Yes", 1, "Yes"),),
        editable=("Display Label", "Active", "Display Order", "Notes Required"), locked=("Option Key",))

    # 3. Customer Settings
    begin("customers", "3. CUSTOMER SETTINGS")
    add("tblCustomerTypes", "Customer Types",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("individual", "Individual", "Yes", 1), ("business", "Business", "Yes", 2)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"),
        note="The Individual and Business meanings are required by Customer validation.")
    add("tblCustomerStatuses", "Customer Statuses",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("active", "Active", "Yes", 1), ("inactive", "Inactive", "Yes", 2),
         ("on_hold", "On Hold", "Yes", 3)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"))
    ws.cell(row, 1, "Customer Owners use the shared Owners table below; no duplicate owner list is created.")
    style_note(ws.cell(row, 1))
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    row += 2

    # 4. Deal & Pipeline Settings
    begin("deals", "4. DEAL & PIPELINE SETTINGS")
    add("tblDealStages", "Deal Stages & Probabilities",
        ("Stage Key", "Stage Name", "Probability", "Stage Category", "Active", "Display Order", "Description"),
        (("discovery", "Discovery", .10, "Open", "Yes", 1, ""),
         ("qualified", "Qualified", .25, "Open", "Yes", 2, ""),
         ("proposal", "Proposal", .50, "Open", "Yes", 3, ""),
         ("negotiation", "Negotiation", .75, "Open", "Yes", 4, ""),
         ("closed_won", "Closed Won", 1.00, "Won", "Yes", 5, ""),
         ("closed_lost", "Closed Lost", .00, "Lost", "Yes", 6, "")),
        editable=("Stage Name", "Probability", "Display Order", "Description"),
        locked=("Stage Key", "Stage Category", "Active"),
        note="Open-stage probabilities may be changed. Won/Lost meanings and 100%/0% probabilities are protected.")
    deal_bounds = tables["tblDealStages"]
    for r in range(deal_bounds[1], deal_bounds[2] + 1):
        ws.cell(r, 3).number_format = "0%"
    _add_validation(ws, f"C{deal_bounds[1]}:C{deal_bounds[2]}", "0", kind="decimal", operator="between", formula2="1")
    add("tblDealLostReasons", "Closed Lost Reasons",
        ("Option Key", "Display Label", "Active", "Display Order", "Notes Required"),
        (("other", "Other", "Yes", 1, "Yes"),),
        editable=("Display Label", "Active", "Display Order", "Notes Required"), locked=("Option Key",),
        note="A valid reason is required only for Closed Lost Deals.")

    # 5. Activity Settings
    begin("activities", "5. ACTIVITY SETTINGS")
    add("tblActivityTypes", "Activity Types",
        ("Activity Type Key", "Display Name", "Counts as Last Contact?", "Active", "Display Order", "Description"),
        (("call", "Call", "Yes", "Yes", 1, ""), ("email", "Email", "Yes", "Yes", 2, ""),
         ("meeting", "Meeting", "Yes", "Yes", 3, ""), ("demo", "Demo", "Yes", "Yes", 4, ""),
         ("proposal_sent", "Proposal Sent", "Yes", "Yes", 5, ""), ("customer_visit", "Customer Visit", "Yes", "Yes", 6, ""),
         ("message", "Message", "Yes", "Yes", 7, ""), ("note", "Note", "No", "Yes", 8, ""),
         ("other", "Other", "No", "Yes", 9, "")),
        editable=("Display Name", "Counts as Last Contact?", "Active", "Display Order", "Description"),
        locked=("Activity Type Key",))
    add("tblActivityStatuses", "Activity Statuses",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("completed", "Completed", "Yes", 1), ("planned", "Planned", "Yes", 2),
         ("cancelled", "Cancelled", "Yes", 3)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"))
    add("tblActivityDirections", "Directions",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("inbound", "Inbound", "Yes", 1), ("outbound", "Outbound", "Yes", 2),
         ("internal", "Internal", "Yes", 3), ("not_applicable", "Not Applicable", "Yes", 4)),
        editable=("Display Label", "Active", "Display Order"), locked=("Option Key",))
    add("tblActivityOutcomes", "Activity Outcomes",
        ("Option Key", "Display Label", "Active", "Display Order", "Description"),
        (("connected", "Connected", "Yes", 1, ""), ("no_answer", "No Answer", "Yes", 2, ""),
         ("meeting_booked", "Meeting Booked", "Yes", 3, ""), ("follow_up_required", "Follow-up Required", "Yes", 4, ""),
         ("other", "Other", "Yes", 5, "")),
        editable=("Display Label", "Active", "Display Order", "Description"), locked=("Option Key",),
        note="Outcomes are optional for planned/cancelled activities and non-contact notes.")

    # 6. Tasks & Follow-up Settings
    begin("tasks", "6. TASKS & FOLLOW-UP SETTINGS")
    add("tblTaskTypes", "Task Types",
        ("Task Type Key", "Display Name", "Include in Next Follow-up Date?", "Active", "Display Order", "Description"),
        (("follow_up", "Follow-up", "Yes", "Yes", 1, ""), ("call", "Call", "Yes", "Yes", 2, ""),
         ("email", "Email", "Yes", "Yes", 3, ""), ("meeting_preparation", "Meeting Preparation", "No", "Yes", 4, ""),
         ("send_proposal", "Send Proposal", "Yes", "Yes", 5, ""), ("internal_action", "Internal Action", "No", "Yes", 6, ""),
         ("other", "Other", "No", "Yes", 7, "")),
        editable=("Display Name", "Include in Next Follow-up Date?", "Active", "Display Order", "Description"),
        locked=("Task Type Key",))
    add("tblTaskStatuses", "Task Statuses",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("to_do", "To Do", "Yes", 1), ("in_progress", "In Progress", "Yes", 2),
         ("waiting", "Waiting", "Yes", 3), ("completed", "Completed", "Yes", 4),
         ("cancelled", "Cancelled", "Yes", 5)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"))
    add("tblTaskPriorities", "Task Priorities",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("high", "High", "Yes", 1), ("medium", "Medium", "Yes", 2), ("low", "Low", "Yes", 3)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"))
    ws.cell(row, 1, "Due Date remains optional. Open Tasks without a Due Date must stay visible and be flagged; Reminder Date does not send notifications.")
    style_note(ws.cell(row, 1))
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    row += 2

    # 7. Owners & Teams
    begin("owners", "7. OWNERS & TEAMS")
    add("tblOwners", "Owners",
        ("Owner ID", "Owner Name", "Active Status", "Start Date", "End Date"),
        (tuple(),), editable=("Owner Name", "Active Status", "Start Date", "End Date"),
        locked=("Owner ID",), note="Owner IDs are assigned by the controlled identity service; names are display labels.")
    add("tblTeams", "Teams",
        ("Team ID", "Team Name", "Active Status", "Description"),
        (tuple(),), editable=("Team Name", "Active Status", "Description"), locked=("Team ID",))
    add("tblTeamMembershipHistory", "Team Membership History",
        ("Owner ID", "Team ID", "Effective From", "Effective To", "Notes"),
        (tuple(),), editable=("Effective From", "Effective To", "Notes"),
        locked=("Owner ID", "Team ID"))
    for table_name in ("tblOwners", "tblTeams"):
        bounds = tables[table_name]
        status_col = 3
        _add_validation(ws, f"{get_column_letter(status_col)}{bounds[1]}:{get_column_letter(status_col)}{bounds[2]}", ACTIVE_STATES)
    ws.cell(row, 1, "Membership dates are inclusive. One Owner may have only one primary Team at a time; overlapping ranges are rejected by the Settings service.")
    style_note(ws.cell(row, 1))
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    row += 2

    # 8. Sales Target Settings
    begin("targets", "8. SALES TARGET SETTINGS")
    add("tblTargetScopes", "Target Scopes",
        ("Option Key", "Display Label", "Active", "Display Order"),
        (("individual", "Individual", "Yes", 1), ("team", "Team", "Yes", 2)),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active"))
    add("tblTargetPeriodTypes", "Target Period Types",
        ("Option Key", "Display Label", "Active", "Display Order", "Period Rule"),
        (("monthly", "Monthly", "Yes", 1, "Calendar month"),
         ("quarterly", "Quarterly", "Yes", 2, "Calendar quarter"),
         ("annual", "Annual", "Yes", 3, "Calendar year (Jan–Dec)"),
         ("custom", "Custom", "Yes", 4, "User-defined inclusive date range")),
        editable=("Display Label", "Display Order"), locked=("Option Key", "Active", "Period Rule"),
        note="Target Status and achievement calculations are not editable Settings options.")

    # 9. ID & Record Management
    begin("ids", "9. ID & RECORD MANAGEMENT")
    add("tblCRMIDReference", "Canonical ID Prefix Reference",
        ("Record Type", "Prefix", "Sequence Width", "Allocator Status"),
        (("Leads", "LEAD", 4, "Not connected"),
         ("Customers", "CUST", 4, "Not connected"),
         ("Deals", "DEAL", 4, "Not connected"),
         ("Activities", "ACT", 4, "Not connected"),
         ("Tasks", "TASK", 4, "Not connected"),
         ("Sales Targets", "TGT", 4, "Not connected")),
        locked=("Record Type", "Prefix", "Sequence Width", "Allocator Status"),
        note="Reference only. Permanent ID issuance is not connected to this workbook scaffold.")
    add("tblIssuedIDRegistry", "Protected Issued-ID Registry (Reserved for Approved Backend)",
        ("Record Type", "Issued ID", "Issue Date", "Record Status", "Archive Reference"),
        (tuple(),), locked=("Record Type", "Issued ID", "Issue Date", "Record Status", "Archive Reference"),
        note="Do not type, sort or edit IDs here. The production registry belongs to the authorized central service.")

    # 10. Customization & Configuration
    begin("customization", "10. CUSTOMIZATION & CONFIGURATION")
    add("tblCustomFieldDefinitions", "Custom Field Definitions",
        ("Custom Field Key", "Record Type", "Display Label", "Data Type", "Required", "Active", "Dropdown Source", "Display Order"),
        (tuple(),), editable=("Record Type", "Display Label", "Data Type", "Required", "Active", "Dropdown Source", "Display Order"),
        locked=("Custom Field Key",),
        note="Up to five fields per supported record type is a design target only; tested capacity is not yet established.")
    add("tblCustomDropdownOptions", "Custom Dropdown Options",
        ("Option Key", "Dropdown Source", "Display Label", "Active", "Display Order"),
        (tuple(),), editable=("Dropdown Source", "Display Label", "Active", "Display Order"),
        locked=("Option Key",))
    add("tblDisplayPreferences", "Display Preferences",
        ("Preference Key", "Preference", "Value", "Description"),
        (("section_labels", "Section Labels", "Default", "Client terminology may be documented here."),
         ("visible_optional_fields", "Visible Optional Fields", "Default", "Presentation preference only.")),
        editable=("Value",), locked=("Preference Key", "Preference", "Description"))
    ws.cell(row, 1, "Client Configuration Notes")
    style_header(ws.cell(row, 1), color=PALETTE["teal"])
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 3, end_column=8)
    ws.cell(row + 1, 1, "Record approved terminology, list changes, custom-field decisions and client-specific configuration. Never store passwords, API keys or secrets.")
    style_input_cell(ws.cell(row + 1, 1))
    ws.cell(row + 1, 1).protection = ws.cell(row + 1, 1).protection.copy(locked=False)
    row += 5
    add("tblConfigurationChangeLog", "Manual Configuration Change Log",
        ("Change Date", "Changed By", "Setting Group", "Setting or Option Key", "Previous Value", "New Value", "Reason / Approval Note"),
        (tuple(),), editable=("Change Date", "Changed By", "Setting Group", "Setting or Option Key", "Previous Value", "New Value", "Reason / Approval Note"),
        note="Manual audit aid only. It does not automatically detect or record every Settings edit.")

    # Navigation links target the section heading rows.
    for label, key in NAV_ITEMS:
        cell = ws.cell(nav_rows[key], 1 if NAV_ITEMS.index((label, key)) % 2 == 0 else 5)
        cell.hyperlink = f"#'Settings'!A{sections[key]}"
        cell.style = "Hyperlink"
        cell.font = cell.font.copy(bold=True, color=PALETTE["blue"], underline="single")

    # Table validation for common editable status/flag fields.
    for table_name in (
        "tblLeadSources", "tblLeadLostReasons", "tblDealLostReasons",
        "tblActivityTypes", "tblActivityDirections", "tblActivityOutcomes",
        "tblTaskTypes", "tblTargetScopes", "tblTargetPeriodTypes",
        "tblCustomerTypes", "tblCustomerStatuses",
    ):
        bounds = tables[table_name]
        headers = [ws.cell(bounds[0], c).value for c in range(1, ws.max_column + 1)]
        for column_index, header in enumerate(headers, 1):
            if header in {"Active", "Counts as Last Contact?", "Include in Next Follow-up Date?", "Notes Required"}:
                col = get_column_letter(column_index)
                _add_validation(ws, f"{col}{bounds[1]}:{col}{bounds[2]}", YES_NO)

    for col in range(1, 9):
        ws.column_dimensions[get_column_letter(col)].width = (22, 24, 18, 34, 30, 24, 30, 24)[col - 1]
    ws.freeze_panes = "A11"
    ws.sheet_view.zoomScale = 85
    ws.auto_filter.ref = None
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.print_title_rows = "1:3"
    # A3 landscape provides more room for configuration tables and avoids orphaned headings.
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.row_breaks.brk = [Break(id=break_row) for break_row in (45, 88, 124, 169, 201)]

    # Worksheet protection is an accidental-edit guard, not security. No
    # password is set; the central service must enforce real permissions.
    # Default to editable; users may optionally enable sheet protection in Excel.
    ws.protection.sheet = False
    # Allow filtering and sorting ordinary configuration tables; system ID
    # tables remain locked and must be managed by the future central service.
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.insertRows = False
    ws.protection.deleteRows = True
    ws.protection.selectUnlockedCells = True
    ws.protection.selectLockedCells = True

    return {"worksheet": ws, "sections": sections, "navigation": nav_rows,
            "tables": tables, "last_row": row}
