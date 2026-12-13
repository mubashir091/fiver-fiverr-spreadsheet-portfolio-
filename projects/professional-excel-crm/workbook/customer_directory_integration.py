"""Connect the Customer Directory report to the Customers register."""
from __future__ import annotations
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

def _count_formula(first, last, customer_type, status, owner, since_from, *, forced_type=None, forced_status=None):
    added = f"'Customers'!$B$\{first}:$B$\{last}"
    since = f"'Customers'!$L$\{first}:$L$\{last}"
    types = f"'Customers'!$H$\{first}:$H$\{last}"
    statuses = f"'Customers'!$M$\{first}:$M$\{last}"
    owners = f"'Customers'!$N$\{first}:$N$\{last}"
    criteria = [
        added, '"<>"',
        since, f'">="&IF(\{since_from}="",DATE(1900,1,1),\{since_from})',
        types, forced_type if forced_type is not None else f'IF(\{customer_type}="All","<>",\{customer_type})',
        statuses, forced_status if forced_status is not None else f'IF(\{status}="All","<>",\{status})',
        owners, f'IF(\{owner}="All","<>",\{owner})',
    ]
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
        f"$A$\{start+4}", f"$D$\{start+4}", f"$G$\{start+4}", f"$J$\{start+4}"
    )
    total = _count_formula(first, last, customer_type, status, owner, since_from)
    business = _count_formula(first, last, customer_type, status, owner, since_from, forced_type='"Business"')
    individual = _count_formula(first, last, customer_type, status, owner, since_from, forced_type='"Individual"')
    active = _count_formula(first, last, customer_type, status, owner, since_from, forced_status='"Active"')
    metrics = {1: total, 4: business, 7: individual, 10: active}
    for col, formula in metrics.items():
        cell = ws.cell(start + 8, col, "=" + formula)
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
        cell.number_format = "#,##0"
    ws.cell(start + 1, 1).value = (
        "Live directory from tblCustomers. Type, Status, Owner and Customer Since From "
        "filters apply to both the KPI summary and the matching customer list."
    )
    header = start + 11
    output_columns = (1, None, 8, 9, 10, 12, 13, 14)
    added_range = f"'Customers'!$B$\{first}:$B$\{last}"
    since_range = f"'Customers'!$L$\{first}:$L$\{last}"
    type_range = f"'Customers'!$H$\{first}:$H$\{last}"
    status_range = f"'Customers'!$M$\{first}:$M$\{last}"
    owner_range = f"'Customers'!$N$\{first}:$N$\{last}"
    criteria = (
        f'({added_range}<>"")*'
        f'(({customer_type}="All")+({type_range}={customer_type})>0)*'
        f'(({status}="All")+({status_range}={status})>0)*'
        f'(({owner}="All")+({owner_range}={owner})>0)*'
        f'(({since_from}="")+({since_range}>={since_from})>0)'
    )
    for offset in range(1, reports_result.get("detail_rows", 8) + 1):
        row = header + offset
        nth = f"ROWS($A$\{header+1}:A{row})"
        match = (
            f'AGGREGATE(15,6,(ROW({added_range})-ROW(\\'Customers\\'!$B$\{first})+1)/'
            f'({criteria}),{nth})'
        )
        for col, source_col in enumerate(output_columns, 1):
            if source_col is None:
                company = f"INDEX('Customers'!$G$\{first}:$G$\{last},{match})"
                first_name = f"INDEX('Customers'!$D$\{first}:$D$\{last},{match})"
                last_name = f"INDEX('Customers'!$E$\{first}:$E$\{last},{match})"
                value = f'IF({company}<>"",{company},TRIM({first_name}&" "&{last_name}))'
            else:
                letter = get_column_letter(source_col)
                source_range = f"'Customers'!$\{letter}$\{first}:$\{letter}$\{last}"
                value = f"INDEX({source_range},{match})"
            ws.cell(row, col, f'=IFERROR({value},"")')
    return {
        "filters": (customer_type, status, owner, since_from),
        "kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
        "detail_range": f"A{header+1}:H{header+reports_result.get('detail_rows', 8)}",
        "source_table": "tblCustomers",
    }
