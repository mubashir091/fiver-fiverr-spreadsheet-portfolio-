"""Connect Sales Performance and Sales Targets to persisted closure snapshots.

This is a report-generation integration, not a live database connection inside
Excel. A trusted central service supplies the latest snapshot per Deal and
validated records; rerun the report builder to refresh the workbook.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation
from collections.abc import Mapping

from core.sales_targets import calculate_sales_target
from core.settings import resolve_target_owner_identity
from core.validation import _parse_date, is_blank


def _normal(value):
    return "" if is_blank(value) else str(value).strip().casefold()


def _get(row, key):
    if isinstance(row, Mapping):
        return row.get(key)
    aliases = {
        "Owner ID": "owner_id", "Owner Name": "owner_name",
        "Team ID": "team_id", "Team Name": "team_name",
        "Stage Key": "key", "Stage Name": "stage_name",
        "Stage Category": "category",
    }
    return getattr(row, aliases.get(key, key.lower().replace(" ", "_")), None)


def _category(stage_value, stage_settings):
    wanted = _normal(stage_value)
    matches = []
    for row in stage_settings or ():
        if wanted in {_normal(_get(row, "Stage Key")), _normal(_get(row, "Stage Name"))}:
            matches.append(row)
    if len(matches) != 1:
        return None
    category = _normal(_get(matches[0], "Stage Category"))
    return category if category in {"open", "won", "lost"} else None


def _display(index_rows, id_field, name_field):
    return {str(_get(row, id_field) or "").strip().casefold():
            str(_get(row, name_field) or "").strip()
            for row in index_rows if _get(row, id_field)}


def _resolve_filter(value, rows, id_field, name_field, label):
    if _normal(value) in {"", "all"}:
        return None
    wanted = _normal(value)
    matches = [str(_get(row, id_field)).strip() for row in rows
               if wanted in {_normal(_get(row, id_field)), _normal(_get(row, name_field))}]
    if len(matches) != 1:
        raise ValueError(f"{label} filter {value!r} is unknown or ambiguous; use a stable ID.")
    return matches[0]


def _set_kpi(ws, start, values, formats=None):
    columns = (1, 4, 7, 10)
    for col, value in zip(columns, values):
        cell = ws.cell(start + 8, col, value)
        cell.font = cell.font.copy(bold=True)
        if formats and col in formats:
            cell.number_format = formats[col]


def _blank_detail(ws, start, detail_rows, width):
    header = start + 11
    for row in range(header + 1, header + detail_rows + 1):
        for col in range(1, width + 1):
            ws.cell(row, col).value = None
    return header


def connect_historical_sales_reports(
    workbook, *, reports_result, sales_targets_result,
    deals_records, targets_records, closure_snapshots,
    workspace_id, owners, teams, stage_settings, reporting_currency,
    target_scope_choices=None, period_type_choices=None, today=None,
):
    """Populate reports 6/9 and Sales Targets calculated fields from trusted inputs.

    closure_snapshots must contain exactly one latest snapshot per Deal (not the
    full append-only history). Owner/team target selections are resolved to
    stable IDs from Settings at the target period start.
    """
    if "Reports" not in workbook.sheetnames or "Sales Targets" not in workbook.sheetnames:
        raise ValueError("Reports and Sales Targets worksheets are required.")
    if reports_result.get("worksheet") is not workbook["Reports"]:
        raise ValueError("reports_result must reference this workbook's Reports sheet.")
    sections = reports_result.get("section_rows", {})
    if not {"sales_performance", "sales_targets"}.issubset(sections):
        raise ValueError("Reports must include Sales Performance and Sales Targets.")
    if sales_targets_result.get("worksheet") is not workbook["Sales Targets"]:
        raise ValueError("sales_targets_result must reference this workbook's Sales Targets sheet.")

    ws = workbook["Reports"]
    detail_rows = reports_result.get("detail_rows", 8)
    deal_rows = [r for r in deals_records if isinstance(r, dict)]
    snapshot_rows = [x.snapshot if hasattr(x, "snapshot") else x for x in closure_snapshots]
    snapshot_index = {}
    for snapshot in snapshot_rows:
        key = (snapshot.workspace_id.casefold(), snapshot.deal_id.casefold())
        if key in snapshot_index:
            raise ValueError("More than one current closure snapshot was supplied for a Deal.")
        snapshot_index[key] = snapshot

    owner_names = _display(owners, "Owner ID", "Owner Name")
    team_names = _display(teams, "Team ID", "Team Name")
    perf_start = sections["sales_performance"]
    perf_filters = [ws.cell(perf_start + 4, col).value for col in (1, 4, 7, 10)]
    date_from, date_to = _parse_date(perf_filters[0]), _parse_date(perf_filters[1])
    owner_filter = _resolve_filter(perf_filters[2], owners, "Owner ID", "Owner Name", "Owner")
    team_filter = _resolve_filter(perf_filters[3], teams, "Team ID", "Team Name", "Team")

    grouped = defaultdict(lambda: {"count": 0, "value": Decimal("0")})
    warnings = []
    deal_id_counts = defaultdict(int)
    for row in deal_rows:
        if str(row.get("Workspace ID", workspace_id)).casefold() == workspace_id.casefold():
            candidate_id = str(row.get("Deal ID", "")).strip().casefold()
            if candidate_id:
                deal_id_counts[candidate_id] += 1
    for deal in deal_rows:
        if str(deal.get("Workspace ID", workspace_id)).casefold() != workspace_id.casefold():
            continue
        if _category(deal.get("Deal Stage"), stage_settings) != "won":
            continue
        deal_id = str(deal.get("Deal ID", "")).strip()
        key = (workspace_id.casefold(), deal_id.casefold())
        if not deal_id or deal_id_counts.get(deal_id.casefold(), 0) != 1:
            warnings.append(f"{deal_id or '(blank Deal ID)'}: blank or duplicate Deal ID; all matching rows excluded.")
            continue
        snapshot = snapshot_index.get(key)
        close_date = _parse_date(deal.get("Actual Close Date"))
        if not close_date or not snapshot or snapshot.actual_close_date != close_date:
            warnings.append(f"{deal_id}: missing or mismatched current closure snapshot; excluded.")
            continue
        if date_from and close_date < date_from or date_to and close_date > date_to:
            continue
        owner_id, team_id = snapshot.owner_id_at_close, snapshot.team_id_at_close
        if not owner_id:
            warnings.append(f"{deal_id}: unresolved Owner ID at close; excluded.")
            continue
        if owner_filter and owner_id.casefold() != owner_filter.casefold():
            continue
        if team_filter and (not team_id or team_id.casefold() != team_filter.casefold()):
            continue
        try:
            value = Decimal(str(deal.get("Deal Value", "")).strip())
        except (InvalidOperation, ValueError):
            warnings.append(f"{deal_id}: invalid Deal Value; excluded.")
            continue
        if not value.is_finite() or value < 0:
            warnings.append(f"{deal_id}: invalid Deal Value; excluded.")
            continue
        bucket = grouped[(owner_id, team_id)]
        bucket["count"] += 1
        bucket["value"] += value

    performance = []
    for (owner_id, team_id), totals in grouped.items():
        performance.append({
            "owner_id": owner_id, "owner": owner_names.get(owner_id.casefold(), owner_id),
            "team_id": team_id or "", "team": team_names.get((team_id or "").casefold(), "") if team_id else "",
            "count": totals["count"], "value": totals["value"],
            "average": totals["value"] / totals["count"] if totals["count"] else Decimal("0"),
        })
    performance.sort(key=lambda x: (-x["value"], x["owner_id"], x["team_id"]))
    if len(performance) > detail_rows:
        warnings.append(f"Sales Performance detail overflow: {len(performance) - detail_rows} additional owner/team groups are not displayed.")
    total_value = sum((x["value"] for x in performance), Decimal("0"))
    total_count = sum(x["count"] for x in performance)
    top_label = (f'{performance[0]["owner"]} / {performance[0]["team"] or "No team"}'
                 if performance else "—")
    _set_kpi(ws, perf_start, (total_value, total_count,
        total_value / total_count if total_count else Decimal("0"), top_label),
        {1: '#,##0.00;[Red](#,##0.00);-', 4: '#,##0', 7: '#,##0.00;[Red](#,##0.00);-'})
    header = _blank_detail(ws, perf_start, detail_rows, 7)
    for offset, item in enumerate(performance[:detail_rows], 1):
        values = (item["owner_id"], item["owner"], item["team_id"], item["team"],
                  item["count"], item["value"], item["average"])
        for col, value in enumerate(values, 1):
            cell = ws.cell(header + offset, col, value)
            if col in (6, 7):
                cell.number_format = '#,##0.00;[Red](#,##0.00);-'
    note_row = header + detail_rows + 2
    ws.cell(note_row, 1).value = (
        "GENERATED FROM CENTRAL CLOSURE HISTORY: one latest immutable Owner/Team snapshot per Deal; "
        "only Closed Won bookings are included. Filters apply to Actual Close Date and historical IDs. "
        "Rerun the trusted report builder to refresh this workbook."
    )

    target_start = sections["sales_targets"]
    target_filters = [ws.cell(target_start + 4, col).value for col in (1, 4, 7, 10)]
    filter_start, filter_end = _parse_date(target_filters[0]), _parse_date(target_filters[1])
    target_owner_filter, target_scope_filter = _normal(target_filters[2]), _normal(target_filters[3])
    target_calculations = []
    report_target_calculations = []
    target_warnings = []
    sales_ws = sales_targets_result["worksheet"]
    first = sales_targets_result["first_data_row"]
    last = sales_targets_result["last_data_row"]
    sheet_rows = {}
    for row in range(first, last + 1):
        target_id = str(sales_ws.cell(row, 1).value or "").strip()
        if target_id:
            sheet_rows[target_id.casefold()] = row

    target_id_counts = defaultdict(int)
    for row in targets_records:
        if isinstance(row, dict):
            candidate_id = str(row.get("Target ID", "")).strip().casefold()
            if candidate_id:
                target_id_counts[candidate_id] += 1
    for target in targets_records:
        if not isinstance(target, dict):
            continue
        target_id = str(target.get("Target ID", "")).strip()
        if not target_id or target_id_counts.get(target_id.casefold(), 0) != 1:
            issue = f"{target_id or '(blank Target ID)'}: blank or duplicate Target ID; excluded."
            target_calculations.append((target, None, issue))
            target_warnings.append(issue)
            continue
        start_date = _parse_date(target.get("Period Start Date"))
        end_date = _parse_date(target.get("Period End Date"))
        if not start_date or not end_date:
            issue = f"{target_id}: invalid target period dates."
            target_calculations.append((target, None, issue))
            target_warnings.append(issue)
            continue
        resolution = resolve_target_owner_identity(
            workspace_id, target.get("Target Owner"), target.get("Target Scope"),
            owners, teams, as_of=start_date,
            scope_choices=target_scope_choices, require_active=False,
        )
        if resolution.issue:
            target_calculations.append((target, None, resolution.issue))
            target_warnings.append(f"{target_id}: {resolution.issue}")
            continue
        result = calculate_sales_target(
            target, deal_rows, snapshot_rows, workspace_id=workspace_id,
            target_owner_id=resolution.owner_id, stage_settings=stage_settings,
            reporting_currency=reporting_currency, today=today,
            target_scope_choices=target_scope_choices,
            period_type_choices=period_type_choices,
        )
        target_calculations.append((target, result, None))
        row = sheet_rows.get(target_id.casefold())
        if row and not result.issues:
            for col, value in ((10, result.actual_won_sales), (11, result.actual_won_deals),
                               (12, result.sales_achievement), (13, result.remaining_sales_target),
                               (14, result.remaining_deals_target), (15, result.target_status)):
                sales_ws.cell(row, col, float(value) if isinstance(value, Decimal) else value)
        matches_report_filters = (
            (not filter_start or start_date >= filter_start)
            and (not filter_end or end_date <= filter_end)
            and (target_owner_filter in {"", "all"} or target_owner_filter in {
                _normal(target.get("Target Owner")), _normal(target_id), _normal(resolution.owner_id)
            })
            and (target_scope_filter in {"", "all"} or target_scope_filter in {
                _normal(target.get("Target Scope")), _normal(resolution.scope)
            })
        )
        if matches_report_filters:
            report_target_calculations.append((target, result, None))

    valid = [(t, r) for t, r, issue in report_target_calculations if r and not r.issues]
    for target, result, issue in target_calculations:
        if result and result.warnings:
            target_warnings.extend(f"{target.get('Target ID')}: {warning}" for warning in result.warnings)
    if len(valid) > detail_rows:
        target_warnings.append(f"Sales Targets detail overflow: {len(valid) - detail_rows} additional targets are not displayed.")
    total_target = sum((Decimal(str(t["Sales Target"])) for t, _ in valid), Decimal("0"))
    total_actual = sum((r.actual_won_sales for _, r in valid), Decimal("0"))
    remaining = sum((r.remaining_sales_target for _, r in valid), Decimal("0"))
    achievement = total_actual / total_target if total_target else Decimal("0")
    _set_kpi(ws, target_start, (total_target, total_actual, achievement, remaining),
        {1: '#,##0.00;[Red](#,##0.00);-', 4: '#,##0.00;[Red](#,##0.00);-', 7: '0.0%', 10: '#,##0.00;[Red](#,##0.00);-'})
    header = _blank_detail(ws, target_start, detail_rows, 10)
    for offset, (target, result) in enumerate(valid[:detail_rows], 1):
        values = (target.get("Target ID"), target.get("Target Name"), target.get("Target Owner"),
                  target.get("Target Scope"), target.get("Period Start Date"), target.get("Period End Date"),
                  target.get("Sales Target"), result.actual_won_sales, result.sales_achievement,
                  result.remaining_sales_target)
        for col, value in enumerate(values, 1):
            cell = ws.cell(header + offset, col, float(value) if isinstance(value, Decimal) else value)
            if col in (5, 6):
                cell.number_format = "dd-mmm-yyyy"
            elif col in (7, 8, 10):
                cell.number_format = '#,##0.00;[Red](#,##0.00);-'
            elif col == 9:
                cell.number_format = "0.0%"
    note_row = header + detail_rows + 2
    ws.cell(note_row, 1).value = (
        "GENERATED FROM CENTRAL CLOSURE HISTORY: actuals use eligible Closed Won bookings and the "
        "latest persisted Owner/Team IDs at close. Targets with unresolved identity or data issues are excluded. "
        f"Excluded/data-quality warnings: {len(target_warnings)}. "
        f"Overflow not displayed: {max(0, len(valid) - detail_rows)}. "
        "Rerun the trusted report builder to refresh this workbook."
    )
    sales_note = sales_ws.cell(sales_targets_result.get("note_row", last + 3), 1)
    sales_note.value = (
        "CALCULATED FROM CENTRAL CLOSURE HISTORY: actuals use eligible Closed Won bookings and "
        "the latest persisted Owner/Team IDs at close. This workbook is a generated report snapshot; "
        "the trusted service must refresh it after CRM changes."
    )
    return {"sales_performance": tuple(performance),
            "sales_targets": tuple((t.get("Target ID"), r, issue) for t, r, issue in target_calculations),
            "warnings": tuple(warnings + target_warnings)}
