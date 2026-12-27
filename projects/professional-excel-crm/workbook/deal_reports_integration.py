"""Connect Deals & Pipeline and Won/Lost Analysis to tblDeals and Settings."""
from __future__ import annotations
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

def _ranges(first, last):
    return {
        "created": f"'Deals & Pipeline'!$F${first}:$F${last}",
        "owner": f"'Deals & Pipeline'!$G${first}:$G${last}",
        "stage": f"'Deals & Pipeline'!$H${first}:$H${last}",
        "value": f"'Deals & Pipeline'!$J${first}:$J${last}",
        "weighted": f"'Deals & Pipeline'!$K${first}:$K${last}",
        "expected": f"'Deals & Pipeline'!$L${first}:$L${last}",
        "actual": f"'Deals & Pipeline'!$M${first}:$M${last}",
        "lost": f"'Deals & Pipeline'!$N${first}:$N${last}",
    }

def _sum_stage_terms(stage_first, stage_last, category, stage_filter, ranges, owner_filter, date_from, date_to, *, sum_range=None, lost_filter=None):
    terms = []
    for settings_row in range(stage_first, stage_last + 1):
        stage_name = f"'Settings'!$B${settings_row}"
        category_cell = f"'Settings'!$D${settings_row}"
        active_cell = f"'Settings'!$E${settings_row}"
        date_range = ranges["expected"] if category == "Open" else ranges["actual"]
        base = [
            ranges["created"], '"<>"',
            ranges["stage"], stage_name,
            date_range, f'">="&IF({date_from}="",DATE(1900,1,1),{date_from})',
            date_range, f'"<="&IF({date_to}="",DATE(9999,12,31),{date_to})',
        ]
        if lost_filter is not None:
            base += [ranges["lost"], f'IF({lost_filter}="All","<>",{lost_filter})']
        fn = "COUNTIFS" if sum_range is None else "SUMIFS"
        all_args = base if sum_range is None else [sum_range] + base
        owner_args = base + [ranges["owner"], owner_filter] if sum_range is None else [sum_range] + base + [ranges["owner"], owner_filter]
        all_formula = f"{fn}(" + ",".join(all_args) + ")"
        owner_formula = f"{fn}(" + ",".join(owner_args) + ")"
        terms.append(
            f'IF(AND({category_cell}="{category}",{active_cell}="Yes",'
            f'OR({stage_filter}="All",{stage_filter}={stage_name})),'
            f'IF({owner_filter}="All",{all_formula},{owner_formula}),0)'
        )
    return "+".join(terms) if terms else "0"

def connect_deal_reports(workbook: Workbook, *, deals_result: dict, settings_result: dict, reports_result: dict) -> dict:
    if "Deals & Pipeline" not in workbook.sheetnames or "Settings" not in workbook.sheetnames or "Reports" not in workbook.sheetnames:
        raise ValueError("Deals & Pipeline, Settings and Reports worksheets are required.")
    if deals_result.get("table_name") != "tblDeals":
        raise ValueError("Deal reports require the approved tblDeals source table.")
    if reports_result.get("worksheet") is not workbook["Reports"]:
        raise ValueError("reports_result must reference this workbook's Reports worksheet.")
    settings_tables = settings_result.get("tables", {})
    if not {"tblDealStages", "tblDealLostReasons"}.issubset(settings_tables):
        raise ValueError("Settings must include Deal Stages and Deal Lost Reasons tables.")
    sections = reports_result.get("section_rows", {})
    if not {"deals_pipeline", "won_lost_analysis"}.issubset(sections):
        raise ValueError("Reports worksheet must include Deals & Pipeline and Won/Lost Analysis.")

    first, last = deals_result["first_data_row"], deals_result["last_data_row"]
    ranges = _ranges(first, last)
    _, stage_first, stage_last = settings_tables["tblDealStages"]
    _, reason_first, reason_last = settings_tables["tblDealLostReasons"]
    connected = {}

    # Report 4: open pipeline, using Settings stage categories rather than fixed labels.
    start = sections["deals_pipeline"]
    stage_filter, owner_filter, date_from, date_to = (
        f"$A${start+4}", f"$D${start+4}", f"$G${start+4}", f"$J${start+4}"
    )
    count_terms = _sum_stage_terms(stage_first, stage_last, "Open", stage_filter, ranges, owner_filter, date_from, date_to)
    value_terms = _sum_stage_terms(stage_first, stage_last, "Open", stage_filter, ranges, owner_filter, date_from, date_to, sum_range=ranges["value"])
    weighted_terms = _sum_stage_terms(stage_first, stage_last, "Open", stage_filter, ranges, owner_filter, date_from, date_to, sum_range=ranges["weighted"])
    metrics = {
        1: f"=({count_terms})",
        4: f"=({value_terms})",
        7: f"=({weighted_terms})",
        10: f"=IFERROR(({value_terms})/({count_terms}),0)",
    }
    for col, formula in metrics.items():
        cell = workbook["Reports"].cell(start + 8, col, formula)
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
        cell.number_format = "#,##0" if col == 1 else '#,##0.00;[Red](#,##0.00);-'
    workbook["Reports"].cell(start + 1, 1).value = (
        "Open pipeline uses active Settings stages categorized Open. Stage, Owner and "
        "Expected Close date filters apply to KPIs and detail rows; weighted value is Deal Value × Stage Probability."
    )

    header = start + 11
    output_columns = (1, 2, None, 8, 7, 10, 9, 11, 12)
    for offset in range(last - first + 1):
        row, source_row = header + 1 + offset, first + offset
        stage_cell = f"'Deals & Pipeline'!$H${source_row}"
        stage_settings_test = (
            f'COUNTIFS(\'Settings\'!$B${stage_first}:$B${stage_last},{stage_cell},'
            f'\'Settings\'!$D${stage_first}:$D${stage_last},"Open",'
            f'\'Settings\'!$E${stage_first}:$E${stage_last},"Yes")>0'
        )
        conditions = (
            f"'Deals & Pipeline'!$F${source_row}<>" + '""',
            stage_settings_test,
            f'OR({stage_filter}="All",{stage_cell}={stage_filter})',
            f"OR({owner_filter}=\"All\",'Deals & Pipeline'!$G${source_row}={owner_filter})",
            f"OR({date_from}=\"\",'Deals & Pipeline'!$L${source_row}>={date_from})",
            f"OR({date_to}=\"\",'Deals & Pipeline'!$L${source_row}<={date_to})",
        )
        match = "AND(" + ",".join(conditions) + ")"
        for col, source_col in enumerate(output_columns, 1):
            if source_col is None:
                lead = f"'Deals & Pipeline'!$D${source_row}"
                customer = f"'Deals & Pipeline'!$E${source_row}"
                value = f'IF(AND({customer}="",{lead}=""),"",IF({customer}<>"",{customer},{lead}))'
            else:
                letter = get_column_letter(source_col)
                source_cell = f"'Deals & Pipeline'!${letter}${source_row}"
                value = f'IF({source_cell}="","",{source_cell})'
            workbook["Reports"].cell(row, col, f'=IF({match},{value},"")')
    note_row = header + reports_result.get("detail_rows", 8) + 2
    workbook["Reports"].cell(note_row, 1).value = (
        "LIVE REPORT: Open Deals, pipeline value and weighted forecast calculate from tblDeals and active Settings stages. "
        "Nonmatching source rows remain blank; use the detail table filters to hide blanks. Source records are not modified."
    )
    connected["deals_pipeline"] = {"kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
                                   "detail_range": f"A{header+1}:I{header+(last-first+1)}"}

    # Report 5: Won/Lost Analysis; Lost Reason narrows Lost only, not Won.
    start = sections["won_lost_analysis"]
    date_from, date_to, owner_filter, lost_filter = (
        f"$A${start+4}", f"$D${start+4}", f"$G${start+4}", f"$J${start+4}"
    )
    won_count = _sum_stage_terms(stage_first, stage_last, "Won", '"All"', ranges, owner_filter, date_from, date_to)
    lost_count = _sum_stage_terms(stage_first, stage_last, "Lost", '"All"', ranges, owner_filter, date_from, date_to, lost_filter=lost_filter)
    won_value = _sum_stage_terms(stage_first, stage_last, "Won", '"All"', ranges, owner_filter, date_from, date_to, sum_range=ranges["value"])
    metrics = {
        1: f"=({won_count})",
        4: f"=({lost_count})",
        7: f"=IFERROR(({won_count})/(({won_count})+({lost_count})),0)",
        10: f"=({won_value})",
    }
    for col, formula in metrics.items():
        cell = workbook["Reports"].cell(start + 8, col, formula)
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
        cell.number_format = "0.0%" if col == 7 else ("#,##0" if col in (1, 4) else '#,##0.00;[Red](#,##0.00);-')
    workbook["Reports"].cell(start + 1, 1).value = (
        "Closed outcomes use active Settings stages categorized Won or Lost. Date and Owner filter both outcomes; "
        "Lost Reason narrows Closed Lost only and does not remove Closed Won deals from the win-rate numerator."
    )

    header = start + 11
    output_columns = (1, 2, 7, None, 10, 13, 14)
    for offset in range(last - first + 1):
        row, source_row = header + 1 + offset, first + offset
        stage_cell = f"'Deals & Pipeline'!$H${source_row}"
        won_test = (
            f'COUNTIFS(\'Settings\'!$B${stage_first}:$B${stage_last},{stage_cell},'
            f'\'Settings\'!$D${stage_first}:$D${stage_last},"Won",'
            f'\'Settings\'!$E${stage_first}:$E${stage_last},"Yes")'
        )
        lost_test = (
            f'COUNTIFS(\'Settings\'!$B${stage_first}:$B${stage_last},{stage_cell},'
            f'\'Settings\'!$D${stage_first}:$D${stage_last},"Lost",'
            f'\'Settings\'!$E${stage_first}:$E${stage_last},"Yes")'
        )
        conditions = (
            f"'Deals & Pipeline'!$F${source_row}<>" + '""',
            f"'Deals & Pipeline'!$M${source_row}>=" + f'IF({date_from}="",DATE(1900,1,1),{date_from})',
            f"'Deals & Pipeline'!$M${source_row}<=" + f'IF({date_to}="",DATE(9999,12,31),{date_to})',
            f"OR({owner_filter}=\"All\",'Deals & Pipeline'!$G${source_row}={owner_filter})",
            f'OR({won_test}>0,AND({lost_test}>0,OR({lost_filter}="All",\'Deals & Pipeline\'!$N${source_row}={lost_filter})))',
        )
        match = "AND(" + ",".join(conditions) + ")"
        for col, source_col in enumerate(output_columns, 1):
            if source_col is None:
                value = f'IF({won_test}>0,"Closed Won","Closed Lost")'
            else:
                letter = get_column_letter(source_col)
                source_cell = f"'Deals & Pipeline'!${letter}${source_row}"
                value = f'IF({source_cell}="","",{source_cell})'
            workbook["Reports"].cell(row, col, f'=IF({match},{value},"")')
    note_row = header + reports_result.get("detail_rows", 8) + 2
    workbook["Reports"].cell(note_row, 1).value = (
        "LIVE REPORT: Closed outcomes, win rate and Won value calculate from tblDeals and active Settings stage categories. "
        "Lost Reason filters Closed Lost details/counts only; nonmatching rows remain blank. Source records are not modified."
    )
    connected["won_lost_analysis"] = {"kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
                                      "detail_range": f"A{header+1}:G{header+(last-first+1)}"}
    return connected
