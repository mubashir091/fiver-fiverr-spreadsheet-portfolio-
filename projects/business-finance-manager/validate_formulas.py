from datetime import date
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
    finally:
        wb.close()


def main():
    if not SOURCE.is_file():
        raise FileNotFoundError(f"Workbook not found: {SOURCE}. Run generate.py and apply_input_safeguards.py first.")
    if shutil.which("libreoffice") is None:
        raise RuntimeError("LibreOffice is required for this formula-recalculation check.")

    scenarios = [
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
        for name, movements, checks in scenarios:
            run_scenario(temp_root, name, movements, checks)

    print("Finance formula checks passed: weighted average, purchase after sale, overselling recovery, invalid purchase cost, missing SKU, invalid date, invalid movement, invalid quantity and repeated out-of-order rows.")


if __name__ == "__main__":
    main()
