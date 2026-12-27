"""Connect Activities & Engagement and Tasks & Follow-ups reports to source registers."""
from __future__ import annotations
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

def _owner_count(base, owner_range, owner_filter):
    all_formula = "COUNTIFS(" + ",".join(base) + ")"
    owner_formula = "COUNTIFS(" + ",".join(base + [owner_range, owner_filter]) + ")"
    return f'IF({owner_filter}="All",{all_formula},{owner_formula})'

def _activity_count(first, last, date_from, date_to, type_filter, owner_filter, completed_label, *, forced_type=None):
    dates = f"'Activities'!$B${first}:$B${last}"
    types = f"'Activities'!$D${first}:$D${last}"
    statuses = f"'Activities'!$G${first}:$G${last}"
    owners = f"'Activities'!$O${first}:$O${last}"
    base = [
        dates, '"<>"', statuses, completed_label,
        types, f'IF({type_filter}="All","<>",{type_filter})',
        dates, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
        dates, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
    ]
    if forced_type is not None:
        base += [types, forced_type]
    return _owner_count(base, owners, owner_filter)

def _task_status_count(first, last, status_row, date_from, date_to, owner_filter, status_filter, mode):
    created = f"'Follow-ups & Tasks'!$G${first}:$G${last}"
    due = f"'Follow-ups & Tasks'!$H${first}:$H${last}"
    owners = f"'Follow-ups & Tasks'!$J${first}:$J${last}"
    statuses = f"'Follow-ups & Tasks'!$E${first}:$E${last}"
    status_label = f"'Settings'!$B${status_row}"
    base = [created, '"<>"', statuses, status_label]
    if mode in {"open", "completed"}:
        all_formula = "COUNTIFS(" + ",".join(base) + ")"
        date_formula = "COUNTIFS(" + ",".join(base + [
            due, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
            due, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
        ]) + ")"
        date_count = f'IF(AND({date_from}="",{date_to}=""),{all_formula},{date_formula})'
    elif mode == "overdue":
        criteria = base + [due, '"<>"', due, '"<"&TODAY()']
        all_formula = "COUNTIFS(" + ",".join(criteria) + ")"
        date_formula = "COUNTIFS(" + ",".join(criteria + [
            due, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
            due, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
        ]) + ")"
        date_count = f'IF(AND({date_from}="",{date_to}=""),{all_formula},{date_formula})'
    elif mode == "today":
        criteria = base + [due, "TODAY()"]
        date_formula = "COUNTIFS(" + ",".join(criteria + [
            due, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
            due, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
        ]) + ")"
        date_count = date_formula
    else:
        raise ValueError(f"Unsupported Task KPI mode: {mode}")

    if mode in {"open", "completed"}:
        owner_selected = (
            f'IF(AND({date_from}="",{date_to}=""),'
            + "COUNTIFS(" + ",".join(base + [owners, owner_filter]) + "),"
            + "COUNTIFS(" + ",".join(base + [
                due, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
                due, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
                owners, owner_filter,
            ]) + "))"
        )
    elif mode == "overdue":
        owner_selected = (
            f'IF(AND({date_from}="",{date_to}=""),'
            + "COUNTIFS(" + ",".join(base + [due, '"<>"', due, '"<"&TODAY()', owners, owner_filter]) + "),"
            + "COUNTIFS(" + ",".join(base + [
                due, '"<>"', due, '"<"&TODAY()',
                due, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
                due, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
                owners, owner_filter,
            ]) + "))"
        )
    else:
        owner_selected = "COUNTIFS(" + ",".join(base + [
            due, "TODAY()",
            due, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
            due, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
            owners, owner_filter,
        ]) + ")"
    return (
        f'IF(AND(\'Settings\'!$A${status_row}<>"",\'Settings\'!$C${status_row}="Yes",'
        f'OR({status_filter}="All",{status_filter}={status_label})),'
        f'IF({owner_filter}="All",{date_count},{owner_selected}),0)'
    )

def connect_activity_task_reports(workbook: Workbook, *, activities_result: dict, tasks_result: dict,
                                  settings_result: dict, reports_result: dict) -> dict:
    required_sheets = {"Activities", "Follow-ups & Tasks", "Settings", "Reports"}
    if not required_sheets.issubset(workbook.sheetnames):
        raise ValueError("Activities, Follow-ups & Tasks, Settings and Reports worksheets are required.")
    if activities_result.get("table_name") != "tblActivities":
        raise ValueError("Activity report requires the approved tblActivities source table.")
    if tasks_result.get("table_name") != "tblTasks":
        raise ValueError("Task report requires the approved tblTasks source table.")
    if reports_result.get("worksheet") is not workbook["Reports"]:
        raise ValueError("reports_result must reference this workbook's Reports worksheet.")
    tables = settings_result.get("tables", {})
    required_tables = {"tblActivityTypes", "tblActivityStatuses", "tblTaskStatuses"}
    if not required_tables.issubset(tables):
        raise ValueError("Settings must include Activity Types, Activity Statuses and Task Statuses.")
    sections = reports_result.get("section_rows", {})
    if not {"activities_engagement", "tasks_followups"}.issubset(sections):
        raise ValueError("Reports worksheet must include Activities & Engagement and Tasks & Follow-ups.")
    report_ws = workbook["Reports"]
    settings_ws = workbook["Settings"]
    connected = {}

    _, activity_type_first, activity_type_last = tables["tblActivityTypes"]
    activity_type_rows = {}
    for row in range(activity_type_first, activity_type_last + 1):
        activity_type_rows[str(settings_ws.cell(row, 1).value).casefold()] = row
    for key in ("call", "meeting", "email"):
        if key not in activity_type_rows:
            raise ValueError(f"Settings is missing the required Activity Type key: {key}.")
    _, activity_status_first, activity_status_last = tables["tblActivityStatuses"]
    completed_rows = [
        row for row in range(activity_status_first, activity_status_last + 1)
        if str(settings_ws.cell(row, 1).value).casefold() == "completed"
    ]
    if len(completed_rows) != 1:
        raise ValueError("Settings must contain exactly one Completed Activity Status.")
    completed_label = f"'Settings'!$B${completed_rows[0]}"

    # Report 7: completed interactions only; Planned and Cancelled are not engagement.
    afirst, alast = activities_result["first_data_row"], activities_result["last_data_row"]
    start = sections["activities_engagement"]
    date_from, date_to, type_filter, owner_filter = (
        f"$A${start+4}", f"$D${start+4}", f"$G${start+4}", f"$J${start+4}"
    )
    total = _activity_count(afirst, alast, date_from, date_to, type_filter, owner_filter, completed_label)
    metrics = {1: f"=({total})"}
    for col, key in ((4, "call"), (7, "meeting"), (10, "email")):
        settings_row = activity_type_rows[key]
        type_label = f"'Settings'!$B${settings_row}"
        count = _activity_count(afirst, alast, date_from, date_to, type_filter, owner_filter,
                                completed_label, forced_type=type_label)
        metrics[col] = f'=IF(\'Settings\'!$A${settings_row}="{key}",({count}),0)'
    for col, formula in metrics.items():
        cell = report_ws.cell(start + 8, col, formula)
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
        cell.number_format = "#,##0"
    report_ws.cell(start + 1, 1).value = (
        "Engagement metrics count Completed Activities only; Planned and Cancelled entries are excluded. "
        "Activity Type and Owner filters apply to KPI cards and details."
    )
    header = start + 11
    output_columns = (1, 2, 4, 5, 10, 11, 12, 15, 9)
    for offset in range(alast - afirst + 1):
        row, source_row = header + 1 + offset, afirst + offset
        activity_date = f"'Activities'!$B${source_row}"
        activity_type = f"'Activities'!$D${source_row}"
        activity_status = f"'Activities'!$G${source_row}"
        activity_owner = f"'Activities'!$O${source_row}"
        conditions = (
            f"'Activities'!$B${source_row}<>" + '""',
            f"{activity_status}={completed_label}",
            f"OR({type_filter}=\"All\",{activity_type}={type_filter})",
            f"OR({owner_filter}=\"All\",{activity_owner}={owner_filter})",
            f"OR({date_from}=\"\",{activity_date}>={date_from})",
            f"OR({date_to}=\"\",{activity_date}<={date_to})",
        )
        match = "AND(" + ",".join(conditions) + ")"
        for col, source_col in enumerate(output_columns, 1):
            letter = get_column_letter(source_col)
            source_cell = f"'Activities'!${letter}${source_row}"
            value = f'IF({source_cell}="","",{source_cell})'
            report_ws.cell(row, col, f'=IF({match},{value},"")')
    note_row = header + reports_result.get("detail_rows", 8) + 2
    report_ws.cell(note_row, 1).value = (
        "LIVE REPORT: Completed engagement metrics and details calculate from tblActivities and Settings display labels. "
        "Planned/Cancelled activities are excluded. Nonmatching rows remain blank; source records are not modified."
    )
    connected["activities_engagement"] = {
        "kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
        "detail_range": f"A{header+1}:I{header+(alast-afirst+1)}",
    }

    # Report 8: keep open Tasks without Due Date visible when no date filter is applied.
    tfirst, tlast = tasks_result["first_data_row"], tasks_result["last_data_row"]
    _, task_status_first, task_status_last = tables["tblTaskStatuses"]
    task_status_rows = {}
    for row in range(task_status_first, task_status_last + 1):
        task_status_rows[str(settings_ws.cell(row, 1).value).casefold()] = row
    for key in ("to_do", "in_progress", "waiting", "completed", "cancelled"):
        if key not in task_status_rows:
            raise ValueError(f"Settings is missing the required Task Status key: {key}.")
    start = sections["tasks_followups"]
    date_from, date_to, owner_filter, status_filter = (
        f"$A${start+4}", f"$D${start+4}", f"$G${start+4}", f"$J${start+4}"
    )
    if not report_ws.cell(start + 4, 7).value:
        report_ws.cell(start + 4, 7).value = "All"
    if not report_ws.cell(start + 4, 10).value:
        report_ws.cell(start + 4, 10).value = "All"
    open_terms, overdue_terms, today_terms = [], [], []
    for key in ("to_do", "in_progress", "waiting"):
        status_row = task_status_rows[key]
        open_terms.append(_task_status_count(tfirst, tlast, status_row, date_from, date_to, owner_filter, status_filter, "open"))
        overdue_terms.append(_task_status_count(tfirst, tlast, status_row, date_from, date_to, owner_filter, status_filter, "overdue"))
        today_terms.append(_task_status_count(tfirst, tlast, status_row, date_from, date_to, owner_filter, status_filter, "today"))
    completed_terms = _task_status_count(tfirst, tlast, task_status_rows["completed"], date_from, date_to, owner_filter, status_filter, "completed")
    metrics = {
        1: f"=({'+'.join(open_terms)})",
        4: f"=({'+'.join(overdue_terms)})",
        7: f"=({'+'.join(today_terms)})",
        10: f"=({completed_terms})",
    }
    for col, formula in metrics.items():
        cell = report_ws.cell(start + 8, col, formula)
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
        cell.number_format = "#,##0"
    report_ws.cell(start + 1, 1).value = (
        "Open = To Do, In Progress or Waiting. Overdue means Due Date before today; Due Today means Due Date equals today. "
        "Open Tasks without a Due Date remain counted when no date filter is set; date filters exclude blank due dates."
    )
    header = start + 11
    output_columns = (1, 2, 4, 6, 8, 10, 5, 11, 12, 13)
    for offset in range(tlast - tfirst + 1):
        row, source_row = header + 1 + offset, tfirst + offset
        created = f"'Follow-ups & Tasks'!$G${source_row}"
        due = f"'Follow-ups & Tasks'!$H${source_row}"
        owner = f"'Follow-ups & Tasks'!$J${source_row}"
        status = f"'Follow-ups & Tasks'!$E${source_row}"
        due_filter = (
            f'OR(AND({date_from}="",{date_to}="",{due}=""),'
            f'AND({due}<>"",OR({date_from}="",{due}>={date_from}),OR({date_to}="",{due}<={date_to})))'
        )
        conditions = (
            f"{created}<>" + '""',
            due_filter,
            f'OR({owner_filter}="All",{owner}={owner_filter})',
            f'OR({status_filter}="All",{status}={status_filter})',
        )
        match = "AND(" + ",".join(conditions) + ")"
        for col, source_col in enumerate(output_columns, 1):
            letter = get_column_letter(source_col)
            source_cell = f"'Follow-ups & Tasks'!${letter}${source_row}"
            value = f'IF({source_cell}="","",{source_cell})'
            report_ws.cell(row, col, f'=IF({match},{value},"")')
    note_row = header + reports_result.get("detail_rows", 8) + 2
    report_ws.cell(note_row, 1).value = (
        "LIVE REPORT: Task status, due-date and owner metrics calculate from tblTasks and Settings status labels. "
        "Open tasks with no due date remain included when no date filter is set. Nonmatching rows remain blank; "
        "the workbook does not send reminders or modify source tasks."
    )
    connected["tasks_followups"] = {
        "kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
        "detail_range": f"A{header+1}:J{header+(tlast-tfirst+1)}",
    }
    return connected
