from datetime import date, datetime, timedelta
from pathlib import Path
import shutil
import subprocess
import tempfile

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
SOURCE = BASE / "output" / "business_finance_manager.xlsx"


def set_inventory_scenario(path, movements):
    wb = load_workbook(path)
    ws = wb["Inventory"]
    for row in range(5, 208):
        for col in range(1, 7):
            ws.cell(row, col).value = None
    for row_number, movement in enumerate(movements, start=5):
        movement_date, sku, item, kind, quantity, unit_cost = movement
        values = (movement_date, sku, item, kind, quantity, unit_cost)
        for col, value in enumerate(values, start=1):
            ws.cell(row_number, col).value = value
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(path)
    wb.close()


def set_payment_scenario(path):
    wb = load_workbook(path)
    future_due_date = date.today() + timedelta(days=30)
    for sheet_name, prefix in (("Receivables", "INV"), ("Payables", "BILL")):
        ws = wb[sheet_name]
        for row in range(3, 205):
            for col in list(range(1, 8)) + [10]:
                ws.cell(row, col).value = None
        scenarios = [
            (f"{prefix}-VALID", "Client", date(2026, 1, 1), future_due_date, "Valid open", 100, 0, None),
            (f"{prefix}-NODUE", "Client", date(2026, 1, 1), None, "Missing due date", 200, 0, None),
            (None, "Client", date(2026, 1, 1), future_due_date, "Missing reference", 300, 0, None),
            (f"{prefix}-OVER", "Client", date(2026, 1, 1), future_due_date, "Overpayment", 100, 120, date(2026, 1, 5)),
            (f"{prefix}-NOPAYDATE", "Client", date(2026, 1, 1), future_due_date, "Missing payment date", 100, 20, None),
            (f"{prefix}-PART", "Client", date(2026, 1, 1), future_due_date, "Valid partial", 50, 10, date(2026, 1, 3)),
        ]
        for row_number, values in enumerate(scenarios, start=3):
            for col, value in enumerate(values[:7], start=1):
                ws.cell(row_number, col).value = value
            ws.cell(row_number, 10).value = values[7]
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(path)
    wb.close()


def run_payment_scenario(temp_root):
    scenario_dir = temp_root / "receivables_payables"
    scenario_dir.mkdir()
    input_path = scenario_dir / SOURCE.name
    shutil.copy2(SOURCE, input_path)
    set_payment_scenario(input_path)
    recalculated = recalculate_with_libreoffice(
        input_path, scenario_dir / "recalculated", scenario_dir / "lo-profile"
    )
    wb = load_workbook(recalculated, data_only=True, read_only=True)
    try:
        expected = [
            (100.0, "Open"),
            (200.0, "MISSING DUE DATE"),
            (None, "MISSING REFERENCE"),
            (None, "OVERPAID"),
            (80.0, "MISSING PAYMENT DATE"),
            (40.0, "Partially Paid"),
        ]
        for sheet_name in ("Receivables", "Payables"):
            ws = wb[sheet_name]
            for row_number, (balance, status) in enumerate(expected, start=3):
                actual_balance = ws.cell(row_number, 8).value
                actual_status = ws.cell(row_number, 9).value
                if balance is None:
                    if actual_balance not in (None, ""):
                        raise AssertionError(
                            f"{sheet_name} row {row_number}: expected blank balance for invalid reference, got {actual_balance!r}"
                        )
                elif actual_balance is None or abs(float(actual_balance) - balance) > 0.0001:
                    raise AssertionError(
                        f"{sheet_name} row {row_number}: expected balance {balance}, got {actual_balance!r}"
                    )
                if actual_status != status:
                    raise AssertionError(
                        f"{sheet_name} row {row_number}: expected status {status!r}, got {actual_status!r}"
                    )
        for cell_ref in ("J7", "A10"):
            actual = wb["Dashboard"][cell_ref].value
            if actual is None or abs(float(actual) - 420.0) > 0.0001:
                raise AssertionError(
                    f"Dashboard!{cell_ref}: expected valid outstanding balance 420.0, got {actual!r}"
                )
    finally:
        wb.close()


def set_journal_bank_scenario(path):
    wb = load_workbook(path)
    journal = wb["Journal"]
    for row in range(17, 27):
        for col in range(1, 7):
            journal.cell(row, col).value = None
    journal_rows = [
        (date(2026, 4, 1), "J007", "Both sides on one line", "Bank", 100, 100),
        (date(2026, 4, 2), "J008", "Balanced debit", "Bank", 100, 0),
        (date(2026, 4, 2), "J008", "Balanced credit", "Sales Revenue", 0, 100),
        (date(2026, 4, 3), "J009", "Negative debit", "Bank", -10, 0),
        (date(2026, 4, 4), None, "Missing journal reference", "Bank", 10, 0),
    ]
    for row_number, values in enumerate(journal_rows, start=17):
        for col, value in enumerate(values, start=1):
            journal.cell(row_number, col).value = value

    bank = wb["Bank Statement"]
    for row in range(3, 8):
        for col in range(1, 7):
            bank.cell(row, col).value = None
    bank_rows = [
        (date(2026, 4, 1), "STMT-001", "Both directions", 100, 100, "J007"),
        (date(2026, 4, 2), None, "Missing bank reference", 100, 0, "J001"),
        (date(2026, 4, 3), "STMT-003", "Unmatched line", 100, 0, None),
        (date(2026, 4, 4), "STMT-004", "Matched by reference", 100, 0, "J001"),
        (date(2026, 4, 5), "STMT-005", "Unknown journal reference", 100, 0, "J999"),
    ]
    for row_number, values in enumerate(bank_rows, start=3):
        for col, value in enumerate(values, start=1):
            bank.cell(row_number, col).value = value

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(path)
    wb.close()


def run_journal_bank_scenario(temp_root):
    scenario_dir = temp_root / "journal_bank"
    scenario_dir.mkdir()
    input_path = scenario_dir / SOURCE.name
    shutil.copy2(SOURCE, input_path)
    set_journal_bank_scenario(input_path)
    recalculated = recalculate_with_libreoffice(
        input_path, scenario_dir / "recalculated", scenario_dir / "lo-profile"
    )
    wb = load_workbook(recalculated, data_only=True, read_only=True)
    try:
        for row_number, expected in ((17, "CHECK"), (18, "BALANCED"), (19, "BALANCED"), (20, "CHECK"), (21, "CHECK")):
            actual = wb["Journal"].cell(row_number, 8).value
            if actual != expected:
                raise AssertionError(f"Journal H{row_number}: expected {expected!r}, got {actual!r}")
        journal_debits = wb["Journal"]["E505"].value
        journal_credits = wb["Journal"]["F505"].value
        journal_difference = wb["Journal"]["G505"].value
        journal_status = wb["Journal"]["H505"].value
        if abs(float(journal_debits) - float(journal_credits)) > 0.0001:
            raise AssertionError(
                f"Journal totals do not balance: debit={journal_debits!r}, credit={journal_credits!r}"
            )
        if abs(float(journal_difference or 0)) > 0.0001 or journal_status != "BALANCED":
            raise AssertionError(
                f"Journal total status incorrect: difference={journal_difference!r}, status={journal_status!r}"
            )
        for row_number, expected in ((3, "CHECK AMOUNT"), (4, "MISSING BANK REF"), (5, "UNMATCHED"), (6, "MATCHED"), (7, "JOURNAL REF NOT FOUND")):
            actual = wb["Bank Statement"].cell(row_number, 7).value
            if actual != expected:
                raise AssertionError(f"Bank Statement G{row_number}: expected {expected!r}, got {actual!r}")
    finally:
        wb.close()


def set_inventory_cogs_scenario(path, category="All", sales_category="Sales", inventory_category="Inventory"):
    wb = load_workbook(path)
    wb["Settings"]["G3"] = sales_category
    wb["Settings"]["H3"] = inventory_category
    wb["Settings"]["E3"] = sales_category
    wb["Settings"]["E10"] = inventory_category
    inv = wb["Inventory"]
    for row in range(5, 208):
        for col in range(1, 7):
            inv.cell(row, col).value = None
    movements = [
        (date(2026, 1, 1), "A", "Widget", "Purchase", 10, 5),
        (date(2026, 1, 10), "A", "Widget", "Sale", 4, 0),
        (date(2026, 2, 1), "B", "Cable", "Purchase", 10, 2),
        (date(2026, 2, 15), "B", "Cable", "Sale", 5, 0),
    ]
    for row_number, movement in enumerate(movements, start=5):
        for col, value in enumerate(movement, start=1):
            inv.cell(row_number, col).value = value
    payroll = wb["Payroll"]
    for row in range(3, 205):
        for col in range(1, 7):
            payroll.cell(row, col).value = None
    tx = wb["Transactions"]
    for row in range(3, 1005):
        for col in range(1, 8):
            tx.cell(row, col).value = None
    transactions = [
        (date(2026, 1, 1), "Income", sales_category, "January sales", 1000, "Bank", "T001"),
        (date(2026, 1, 2), "Expense", "Rent", "January rent", 200, "Bank", "T002"),
        (date(2026, 1, 3), "Expense", inventory_category, "Stock purchase cash movement", 50, "Bank", "T003"),
        (date(2026, 2, 1), "Income", sales_category, "February sales", 500, "Bank", "T004"),
    ]
    for row_number, transaction in enumerate(transactions, start=3):
        for col, value in enumerate(transaction, start=1):
            tx.cell(row_number, col).value = value
    wb["Dashboard"]["B4"] = date(2026, 1, 1)
    wb["Dashboard"]["D4"] = date(2026, 12, 31)
    wb["Dashboard"]["F4"] = category
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(path)
    wb.close()


def run_inventory_cogs_scenario(temp_root):
    scenario_dir = temp_root / "inventory_cogs"
    scenario_dir.mkdir()
    input_path = scenario_dir / SOURCE.name
    shutil.copy2(SOURCE, input_path)
    set_inventory_cogs_scenario(input_path, "All")
    recalculated = recalculate_with_libreoffice(
        input_path, scenario_dir / "recalculated", scenario_dir / "lo-profile"
    )
    wb = load_workbook(recalculated, data_only=True, read_only=True)
    try:
        checks = [
            ("Profit & Loss", "C3", 200.0),
            ("Profit & Loss", "D3", 20.0),
            ("Profit & Loss", "E3", 780.0),
            ("Profit & Loss", "D4", 10.0),
            ("Profit & Loss", "E4", 490.0),
            ("Dashboard", "A7", 1500.0),
            ("Dashboard", "D7", 200.0),
            ("Dashboard", "A13", 30.0),
            ("Dashboard", "G7", 1270.0),
            ("Dashboard", "D36", 20.0),
            ("Dashboard", "D37", 10.0),
            ("Cash Flow", "D3", 250.0),
            ("Cash Flow", "F3", 5750.0),
        ]
        for sheet_name, cell_ref, expected in checks:
            actual = wb[sheet_name][cell_ref].value
            if actual is None or abs(float(actual)-expected)>0.0001:
                raise AssertionError(
                    f"Inventory COGS scenario: {sheet_name}!{cell_ref} expected {expected}, got {actual!r}"
                )
    finally:
        wb.close()

    sales_dir = temp_root / "inventory_cogs_sales_category"
    sales_dir.mkdir()
    sales_input = sales_dir / SOURCE.name
    shutil.copy2(SOURCE, sales_input)
    set_inventory_cogs_scenario(sales_input, "Products", "Products", "Stock Purchases")
    sales_recalc = recalculate_with_libreoffice(
        sales_input, sales_dir / "recalculated", sales_dir / "lo-profile"
    )
    wb = load_workbook(sales_recalc, data_only=True, read_only=True)
    try:
        if abs(float(wb["Dashboard"]["A13"].value)-30.0)>0.0001:
            raise AssertionError("Sales category should include Inventory COGS.")
        if abs(float(wb["Dashboard"]["G7"].value)-1470.0)>0.0001:
            raise AssertionError("Configured sales category net result should deduct Inventory COGS.")
        if abs(float(wb["Dashboard"]["D7"].value))>0.0001:
            raise AssertionError("The custom sales category view should not include the separate stock-purchase expense category.")
    finally:
        wb.close()

    purchase_category_dir = temp_root / "inventory_purchase_category"
    purchase_category_dir.mkdir()
    purchase_category_input = purchase_category_dir / SOURCE.name
    shutil.copy2(SOURCE, purchase_category_input)
    set_inventory_cogs_scenario(purchase_category_input, "All", "Products", "Stock Purchases")
    purchase_category_recalc = recalculate_with_libreoffice(
        purchase_category_input, purchase_category_dir / "recalculated", purchase_category_dir / "lo-profile"
    )
    wb = load_workbook(purchase_category_recalc, data_only=True, read_only=True)
    try:
        if abs(float(wb["Dashboard"]["D7"].value)-200.0)>0.0001:
            raise AssertionError("Configured stock-purchase category must be excluded from operating expenses.")
        if abs(float(wb["Profit & Loss"]["C3"].value)-200.0)>0.0001:
            raise AssertionError("P&L must exclude the configured stock-purchase category.")
        if abs(float(wb["Cash Flow"]["D3"].value)-250.0)>0.0001:
            raise AssertionError("Cash Flow must still include the configured stock-purchase payment.")
    finally:
        wb.close()

    category_dir = temp_root / "inventory_cogs_category"
    category_dir.mkdir()
    category_input = category_dir / SOURCE.name
    shutil.copy2(SOURCE, category_input)
    set_inventory_cogs_scenario(category_input, "Rent")
    category_recalc = recalculate_with_libreoffice(
        category_input, category_dir / "recalculated", category_dir / "lo-profile"
    )
    wb = load_workbook(category_recalc, data_only=True, read_only=True)
    try:
        if abs(float(wb["Dashboard"]["D7"].value)-200.0)>0.0001:
            raise AssertionError("Category filter should retain the selected operating expense.")
        if abs(float(wb["Dashboard"]["A13"].value or 0))>0.0001:
            raise AssertionError("COGS should not be allocated to a non-Sales category view.")
        if abs(float(wb["Dashboard"]["G7"].value)+200.0)>0.0001:
            raise AssertionError("Non-Sales category result should show selected category result before COGS.")
    finally:
        wb.close()

    time_dir = temp_root / "dashboard_end_date_time"
    time_dir.mkdir()
    time_input = time_dir / SOURCE.name
    shutil.copy2(SOURCE, time_input)
    set_inventory_cogs_scenario(time_input, "All")
    wb = load_workbook(time_input)
    wb["Dashboard"]["B4"] = date(2026, 12, 31)
    wb["Dashboard"]["D4"] = date(2026, 12, 31)
    tx = wb["Transactions"]
    tx["A7"] = datetime(2026, 12, 31, 14, 30)
    tx["B7"] = "Income"
    tx["C7"] = "Sales"
    tx["D7"] = "Last-day sales with time"
    tx["E7"] = 75
    inv = wb["Inventory"]
    inv["A9"] = datetime(2026, 12, 31, 14, 30)
    inv["B9"] = "A"
    inv["C9"] = "Widget"
    inv["D9"] = "Sale"
    inv["E9"] = 1
    inv["F9"] = 0
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(time_input)
    wb.close()
    time_recalc = recalculate_with_libreoffice(
        time_input, time_dir / "recalculated", time_dir / "lo-profile"
    )
    wb = load_workbook(time_recalc, data_only=True, read_only=True)
    try:
        for sheet_name, cell_ref, expected in (
            ("Dashboard", "A7", 75.0),
            ("Dashboard", "A13", 5.0),
            ("Dashboard", "G7", 70.0),
            ("Dashboard", "B47", 75.0),
            ("Dashboard", "D47", 5.0),
            ("Profit & Loss", "B14", 75.0),
            ("Profit & Loss", "D14", 5.0),
            ("Profit & Loss", "E14", 70.0),
        ):
            actual = wb[sheet_name][cell_ref].value
            if actual is None or abs(float(actual)-expected)>0.0001:
                raise AssertionError(
                    f"Dashboard end-date time scenario: {sheet_name}!{cell_ref} expected {expected}, got {actual!r}"
                )
    finally:
        wb.close()


def recalculate_with_libreoffice(source_path, output_dir, profile_dir):
    output_dir.mkdir(parents=True, exist_ok=True)
    command = [
        "libreoffice",
        "--headless",
        "-env:UserInstallation=" + profile_dir.as_uri(),
        "--convert-to",
        "xlsx",
        "--outdir",
        str(output_dir),
        str(source_path),
    ]
    result = subprocess.run(command, capture_output=True, text=True, timeout=180)
    output_path = output_dir / source_path.name
    if result.returncode != 0 or not output_path.is_file():
        raise RuntimeError(
            "LibreOffice could not recalculate the Finance workbook. "
            + result.stdout + "\n" + result.stderr
        )
    return output_path


def run_scenario(temp_root, name, movements, checks):
    scenario_dir = temp_root / name
    scenario_dir.mkdir()
    input_path = scenario_dir / SOURCE.name
    shutil.copy2(SOURCE, input_path)
    set_inventory_scenario(input_path, movements)
    recalculated = recalculate_with_libreoffice(
        input_path,
        scenario_dir / "recalculated",
        scenario_dir / "lo-profile",
    )
    wb = load_workbook(recalculated, data_only=True, read_only=True)
    try:
        inventory = wb["Inventory"]
        dashboard = wb["Dashboard"]
        for sheet_name, cell_ref, expected in checks:
            actual = wb[sheet_name][cell_ref].value
            if isinstance(expected, (int, float)):
                if actual is None or abs(float(actual) - expected) > 0.0001:
                    raise AssertionError(
                        f"{name}: {sheet_name}!{cell_ref} expected {expected!r}, got {actual!r}"
                    )
            elif actual != expected:
                raise AssertionError(
                    f"{name}: {sheet_name}!{cell_ref} expected {expected!r}, got {actual!r}"
                )

        if name == "editable_current_value":
            expected_summary = {
                "A3": "TOTAL REMAINING QTY: 150 units",
                "D3": "TOTAL STOCK VALUE: USD 1,130.00",
                "G3": "TOTAL COGS: USD 290.00",
                "J3": "VALIDATION: ALL CLEAR",
            }
            for cell_ref, expected in expected_summary.items():
                actual = inventory[cell_ref].value
                if actual != expected:
                    raise AssertionError(
                        f"editable_current_value: Inventory!{cell_ref} expected {expected!r}, got {actual!r}"
                    )

        if name == "oversell_recovery":
            net_stock_value = sum(
                (inventory.cell(row, 12).value or 0)
                for row in range(5, 208)
            ) - sum(
                (inventory.cell(row, 8).value or 0)
                for row in range(5, 208)
            )
            if abs(net_stock_value - 20.0) > 0.0001:
                raise AssertionError(
                    f"oversell_recovery: underlying stock value expected 20.0, got {net_stock_value!r}"
                )
            if dashboard["J10"].value != "REVIEW INPUTS":
                raise AssertionError("Dashboard must flag the inventory total while overselling is unresolved.")
            if dashboard["G7"].value != "REVIEW INPUTS":
                raise AssertionError("Dashboard net result must be flagged while Inventory validation issues remain.")
            if wb["Profit & Loss"]["E3"].value != "REVIEW INPUTS":
                raise AssertionError("P&L net profit must be flagged while Inventory validation issues remain.")
    finally:
        wb.close()


def run_sample_reconciliation_scenario(temp_root):
    scenario_dir = temp_root / "sample_reconciliation"
    scenario_dir.mkdir()
    recalculated = recalculate_with_libreoffice(
        SOURCE, scenario_dir / "recalculated", scenario_dir / "lo-profile"
    )
    wb = load_workbook(recalculated, data_only=True, read_only=True)
    try:
        checks = [
            ("Dashboard", "A7", 12400.0),
            ("Dashboard", "D7", 8600.0),
            ("Dashboard", "G7", 3596.6666667),
            ("Dashboard", "J7", 0.0),
            ("Dashboard", "A10", 0.0),
            ("Dashboard", "D10", 4750.0),
            ("Dashboard", "G10", 1240.0),
            ("Dashboard", "A13", 203.3333333),
            ("Inventory", "M8", 1126.6666667),
            ("Inventory", "M9", 90.0),
            ("Profit & Loss", "C3", 4300.0),
            ("Profit & Loss", "E3", -1100.0),
            ("Profit & Loss", "C4", 4300.0),
            ("Profit & Loss", "E4", 4696.6666667),
            ("Cash Flow", "D3", 4175.0),
            ("Cash Flow", "F3", 4025.0),
            ("Cash Flow", "D4", 5595.0),
            ("Cash Flow", "F4", 7630.0),
            ("Monthly Budget", "D5", 2500.0),
            ("Monthly Budget", "D12", 2500.0),
            ("Tax", "B5", 3200.0),
            ("Tax", "B6", 9200.0),
            ("Tax", "H5", 320.0),
            ("Tax", "H6", 920.0),
            ("Journal", "E505", 32243.3333333),
            ("Journal", "F505", 32243.3333333),
        ]
        for sheet_name, cell_ref, expected in checks:
            actual = wb[sheet_name][cell_ref].value
            if actual is None or abs(float(actual) - expected) > 0.01:
                raise AssertionError(
                    f"Sample reconciliation: {sheet_name}!{cell_ref} expected {expected}, got {actual!r}"
                )
        summary_checks = {
            "A3": "TOTAL REMAINING QTY: 160 units",
            "D3": "TOTAL STOCK VALUE: USD 1,216.67",
            "G3": "TOTAL COGS: USD 203.33",
            "J3": "VALIDATION: ALL CLEAR",
        }
        for cell_ref, expected in summary_checks.items():
            actual = wb["Inventory"][cell_ref].value
            if actual != expected:
                raise AssertionError(
                    f"Sample inventory summary: Inventory!{cell_ref} expected {expected!r}, got {actual!r}"
                )
        if wb["Journal"]["H505"].value != "BALANCED":
            raise AssertionError("Sample Journal must remain balanced after all manual sample postings.")
        for row_number in range(5, 15):
            if wb["Reconciliation"].cell(row_number, 5).value != "OK":
                raise AssertionError(
                    f"Sample reconciliation row {row_number} expected OK, got {wb['Reconciliation'].cell(row_number, 5).value!r}"
                )
        if wb["Reconciliation"]["D16"].value != "ALL CHECKS PASS":
            raise AssertionError(
                f"Overall reconciliation expected ALL CHECKS PASS, got {wb['Reconciliation']['D16'].value!r}"
            )
    finally:
        wb.close()


def run_dashboard_period_filter_scenario(temp_root):
    scenario_dir = temp_root / "dashboard_period_filters"
    scenario_dir.mkdir()
    input_path = scenario_dir / SOURCE.name
    shutil.copy2(SOURCE, input_path)
    wb = load_workbook(input_path)
    wb["Dashboard"]["B4"] = date(2026, 1, 1)
    wb["Dashboard"]["D4"] = date(2026, 1, 31)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(input_path)
    wb.close()
    recalculated = recalculate_with_libreoffice(
        input_path, scenario_dir / "recalculated", scenario_dir / "lo-profile"
    )
    wb = load_workbook(recalculated, data_only=True, read_only=True)
    try:
        for cell_ref, expected in (("A7", 3200.0), ("D7", 4300.0), ("G7", -1100.0), ("D10", 2375.0), ("G10", 320.0), ("A13", 0.0)):
            actual = wb["Dashboard"][cell_ref].value
            if actual is None or abs(float(actual) - expected) > 0.01:
                raise AssertionError(
                    f"January Dashboard filter: {cell_ref} expected {expected}, got {actual!r}"
                )
    finally:
        wb.close()


def main():
    if not SOURCE.is_file():
        raise FileNotFoundError(f"Workbook not found: {SOURCE}. Run generate.py and apply_input_safeguards.py first.")
    if shutil.which("libreoffice") is None:
        raise RuntimeError("LibreOffice is required for this formula-recalculation check.")

    scenarios = [
        (
            "editable_current_value",
            [
                (date(2026, 1, 2), "SKU-001", "Widget", "Purchase", 100, 8),
                (date(2026, 1, 4), "SKU-002", "Cable", "Purchase", 40, 3),
                (date(2026, 2, 2), "SKU-001", "Widget", "Purchase", 50, 10),
                (date(2026, 2, 2), "SKU-001", "Widget", "Sale", 30, 0),
                (date(2026, 2, 2), "SKU-002", "Cable", "Sale", 10, 0),
            ],
            [
                ("Inventory", "M8", 1040.0),
                ("Inventory", "M9", 90.0),
                ("Dashboard", "G7", 3510.0),
                ("Dashboard", "J10", 1130.0),
                ("Dashboard", "A13", 290.0),
                ("Dashboard", "D37", 290.0),
                ("Profit & Loss", "D4", 290.0),
                ("Profit & Loss", "E4", 4610.0),
            ],
        ),
        (
            "weighted_average",
            [
                (date(2026, 1, 1), "A", "Widget", "Purchase", 10, 2),
                (date(2026, 1, 2), "A", "Widget", "Purchase", 10, 4),
                (date(2026, 1, 3), "A", "Widget", "Sale", 5, 0),
            ],
            [
                ("Inventory", "H7", 15.0),
                ("Inventory", "I7", 15.0),
                ("Inventory", "J7", 3.0),
                ("Dashboard", "J10", 45.0),
                ("Inventory", "K5", "OK"),
                ("Inventory", "K6", "OK"),
                ("Inventory", "K7", "OK"),
                ("Inventory", "M7", 45.0),
            ],
        ),
        (
            "oversell_recovery",
            [
                (date(2026, 1, 1), "A", "Widget", "Purchase", 4, 5),
                (date(2026, 1, 2), "A", "Widget", "Sale", 7, 0),
                (date(2026, 1, 3), "A", "Widget", "Purchase", 5, 10),
            ],
            [
                ("Inventory", "H6", 20.0),
                ("Inventory", "I6", -3.0),
                ("Inventory", "K6", "OVERSOLD"),
                ("Inventory", "L7", 20.0),
                ("Inventory", "I7", 2.0),
                ("Inventory", "J7", 10.0),
                ("Inventory", "M7", 20.0),
            ],
        ),
        (
            "purchase_after_sale",
            [
                (date(2026, 1, 1), "A", "Widget", "Purchase", 10, 2),
                (date(2026, 1, 2), "A", "Widget", "Sale", 2, 0),
                (date(2026, 1, 3), "A", "Widget", "Purchase", 10, 4),
            ],
            [
                ("Inventory", "H6", 4.0),
                ("Inventory", "I7", 18.0),
                ("Inventory", "J7", 3.1111111111),
                ("Inventory", "L7", 40.0),
                ("Inventory", "M7", 56.0),
                ("Dashboard", "J10", 56.0),
            ],
        ),
        (
            "invalid_purchase_cost",
            [
                (date(2026, 1, 1), "A", "Widget", "Purchase", 5, -2),
                (date(2026, 1, 2), "A", "Widget", "Sale", 1, 0),
            ],
            [
                ("Inventory", "K5", "INVALID COST"),
                ("Inventory", "I5", None),
                ("Inventory", "K6", "OVERSOLD"),
                ("Dashboard", "J10", "REVIEW INPUTS"),
            ],
        ),
        (
            "missing_sku",
            [
                (date(2026, 1, 1), " ", "Widget", "Purchase", 5, 10),
            ],
            [
                ("Inventory", "K5", "MISSING SKU"),
                ("Inventory", "I5", None),
                ("Dashboard", "J10", "REVIEW INPUTS"),
            ],
        ),
        (
            "invalid_date",
            [
                ("not-a-date", "A", "Widget", "Purchase", 5, 10),
            ],
            [
                ("Inventory", "K5", "INVALID DATE"),
                ("Inventory", "I5", None),
                ("Dashboard", "J10", "REVIEW INPUTS"),
            ],
        ),
        (
            "invalid_movement",
            [
                (date(2026, 1, 1), "A", "Widget", "Adjustment", 5, 10),
            ],
            [
                ("Inventory", "K5", "INVALID MOVEMENT"),
                ("Inventory", "I5", None),
                ("Dashboard", "J10", "REVIEW INPUTS"),
            ],
        ),
        (
            "invalid_quantity",
            [
                (date(2026, 1, 1), "A", "Widget", "Purchase", 0, 10),
            ],
            [
                ("Inventory", "K5", "INVALID QTY"),
                ("Inventory", "I5", None),
                ("Dashboard", "J10", "REVIEW INPUTS"),
            ],
        ),
        (
            "out_of_order",
            [
                (date(2026, 2, 1), "A", "Widget", "Purchase", 5, 2),
                (date(2026, 1, 1), "A", "Widget", "Purchase", 5, 4),
                (date(2026, 1, 15), "A", "Widget", "Purchase", 5, 3),
            ],
            [
                ("Inventory", "K6", "OUT OF ORDER"),
                ("Inventory", "K7", "OUT OF ORDER"),
                ("Dashboard", "J10", "REVIEW INPUTS"),
            ],
        ),
    ]

    with tempfile.TemporaryDirectory(prefix="finance-formula-check-") as directory:
        temp_root = Path(directory)
        run_sample_reconciliation_scenario(temp_root)
        run_dashboard_period_filter_scenario(temp_root)
        for name, movements, checks in scenarios:
            run_scenario(temp_root, name, movements, checks)
        run_payment_scenario(temp_root)
        run_journal_bank_scenario(temp_root)
        run_inventory_cogs_scenario(temp_root)

    print("Finance formula checks passed: reconciled sample registers, payroll/P&L/budget/cash-flow integration, linked tax base, inventory costing and COGS integration, Receivables/Payables edge cases, journal debit/credit validation and bank statement amount/reference checks.")


if __name__ == "__main__":
    main()
