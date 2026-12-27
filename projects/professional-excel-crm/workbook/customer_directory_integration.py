"""Connect the Customer Directory report to the Customers register."""
from __future__ import annotations
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

def _count_formula(first, last, customer_type, status, owner, since_from, *, forced_type=None, forced_status=None):
    added = f"'Customers'!$B${first}:$B${last}"
    since = f"'Customers'!$L${first}:$L${last}"
    types = f"'Customers'!$H${first}:$H${last}"
    statuses = f"'Customers'!$M${first}:$M${last}"
    owners = f"'Customers'!$N${first}:$N${last}"
    criteria = [
        added, '"<>"',
        since, f'">="&IF({since_from}="",DATE(1900,1,1),{since_from})',
        types, f'IF({customer_type}="All","<>",{customer_type})',
        statuses, f'IF({status}="All","<>",{status})',
        owners, f'IF({owner}="All","<>",{owner})',
    ]
    if forced_type is not None:
        criteria += [types, forced_type]
    if forced_status is not None:
        criteria += [statuses, forced_status]
    return "COUNTIFS(" + ",".join(criteria) + ")"

def connect_customer_directory(workbook: Workbook, *, customers_result: dict, reports_result: dict) -> dict:
    if "Customers" not in workbook.sheetnames or "Reports" not in workbook.sheetnames:
        raise ValueError("Customers and Reports worksheets are required.")
    if customers_result.get("table_name") != "tblCustomers":
        raise ValueError("Customer Directory requires the approved tblCustomers source table.")
    ws = reports_result.get("worksheet")
    if ws is not workbook["Reports"]:
        raise ValueError("reports_result must reference this workbook's Reports worksheet.")
    sections = reports_result.get("section_rows", {})
    if "customer_directory" not in sections:
        raise ValueError("Reports worksheet must include the Customer Directory section.")
    first, last = customers_result["first_data_row"], customers_result["last_data_row"]
    start = sections["customer_directory"]
    customer_type, status, owner, since_from = (
        f"$A${start+4}", f"$D${start+4}", f"$G${start+4}", f"$J${start+4}"
    )
    metrics = {
        1: _count_formula(first, last, customer_type, status, owner, since_from),
        4: _count_formula(first, last, customer_type, status, owner, since_from, forced_type='"Business"'),
        7: _count_formula(first, last, customer_type, status, owner, since_from, forced_type='"Individual"'),
        10: _count_formula(first, last, customer_type, status, owner, since_from, forced_status='"Active"'),
    }
    for col, formula in metrics.items():
        cell = ws.cell(start + 8, col, "=" + formula)
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
        cell.number_format = "#,##0"
    ws.cell(start + 1, 1).value = (
        "Live directory from tblCustomers. Type, Status, Owner and Customer Since From "
        "filters apply to both KPIs and matching rows. Blank detail rows represent "
        "source records that do not match; use the table filters to hide blanks."
    )
    ws.cell(start + 3, 10).alignment = ws.cell(start + 3, 10).alignment.copy(wrap_text=True, vertical="center")
    ws.row_dimensions[start + 3].height = 25
    ws.cell(start + 4, 10).number_format = "dd-mmm-yyyy"
    for target, values in (
        (customer_type, '"All,Individual,Business"'),
        (status, '"All,Active,Inactive,On Hold"'),
    ):
        validation = DataValidation(type="list", formula1=values, allow_blank=False)
        validation.showErrorMessage = True
        validation.errorTitle = "Choose a report filter"
        validation.error = "Select one of the available Customer Directory filters."
        ws.add_data_validation(validation)
        validation.add(target)
    date_validation = DataValidation(type="date", operator="between",
                                     formula1="DATE(1900,1,1)", formula2="DATE(9999,12,31)",
                                     allow_blank=True)
    date_validation.showErrorMessage = True
    date_validation.errorTitle = "Invalid date filter"
    date_validation.error = "Enter a valid Customer Since From date."
    ws.add_data_validation(date_validation)
    date_validation.add(since_from)
    header = start + 11
    output_columns = (1, None, 8, 9, 10, 12, 13, 14)
    report_rows = reports_result.get("detail_rows", 8)
    source_rows = last - first + 1
    if report_rows < source_rows:
        raise ValueError(f"Customer Directory needs at least {source_rows} detail rows to represent the full Customers register.")
    for offset in range(source_rows):
        row = header + 1 + offset
        source_row = first + offset
        conditions = (
            f"'Customers'!$B${source_row}<>" + '""',
            f"OR({customer_type}=\"All\",'Customers'!$H${source_row}={customer_type})",
            f"OR({status}=\"All\",'Customers'!$M${source_row}={status})",
            f"OR({owner}=\"All\",'Customers'!$N${source_row}={owner})",
            f"OR({since_from}=\"\",'Customers'!$L${source_row}>={since_from})",
        )
        match = "AND(" + ",".join(conditions) + ")"
        for col, source_col in enumerate(output_columns, 1):
            if source_col is None:
                company = f"'Customers'!$G${source_row}"
                first_name = f"'Customers'!$D${source_row}"
                last_name = f"'Customers'!$E${source_row}"
                value = f'IF({company}<>"",{company},TRIM({first_name}&" "&{last_name}))'
            else:
                letter = get_column_letter(source_col)
                source_cell = f"'Customers'!${letter}${source_row}"
                value = f'IF({source_cell}="","",{source_cell})'
            ws.cell(row, col, f'=IF({match},{value},"")')
    note_row = header + report_rows + 2
    ws.cell(note_row, 1).value = (
        "LIVE REPORT: Customer Directory KPIs and detail rows calculate from tblCustomers. "
        "Nonmatching source rows remain blank so the full register stays aligned; use the "
        "detail table filters to hide blank rows. Source records are not modified."
    )
    return {
        "filters": (customer_type, status, owner, since_from),
        "kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
        "detail_range": f"A{header+1}:H{header+source_rows}",
        "source_table": "tblCustomers",
        "detail_mode": "register-aligned rows; nonmatching source rows return blank",
    }
