"""Recalculate a selected CRM dashboard filter combination in LibreOffice."""
from __future__ import annotations

import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook


def verify_filter_combination(workbook_path: Path) -> dict[str, object]:
    """Verify Owner=Alex and Lead Source=Website update all five KPIs."""
    with tempfile.TemporaryDirectory(prefix="crm-dashboard-filter-check-") as temp:
        root = Path(temp)
        modified_dir = root / "modified"
        recalculated_dir = root / "recalculated"
        modified_dir.mkdir()
        recalculated_dir.mkdir()
        modified_path = modified_dir / "CRM_Dashboard_Filter_Check.xlsx"

        workbook = load_workbook(workbook_path)
        dashboard = workbook["Dashboard"]
        dashboard["A6"] = "All"
        dashboard["D6"] = "Alex"
        dashboard["G6"] = "Website"
        workbook.save(modified_path)

        result = subprocess.run(
            [
                "libreoffice",
                "--headless",
                "--convert-to",
                "xlsx",
                "--outdir",
                str(recalculated_dir),
                str(modified_path),
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        recalculated_path = recalculated_dir / modified_path.name
        if not recalculated_path.exists():
            raise RuntimeError(
                "LibreOffice did not create a recalculated workbook. "
                f"stdout={result.stdout!r}; stderr={result.stderr!r}"
            )

        checked = load_workbook(recalculated_path, data_only=True)
        values = checked["Dashboard"]
        actual = {
            "total_leads": values["A9"].value,
            "qualified_leads": values["D9"].value,
            "open_pipeline_value": values["G9"].value,
            "won_deals": values["J9"].value,
            "overdue_tasks": values["M9"].value,
        }
        expected = {
            "total_leads": 3,
            "qualified_leads": 2,
            "open_pipeline_value": 49000,
            "won_deals": 1,
            "overdue_tasks": 2,
        }
        if actual != expected:
            raise AssertionError(
                f"Dashboard filter results do not match the sample-data truth. "
                f"Expected {expected}; got {actual}"
            )
        return actual


def main() -> None:
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python scripts/verify_dashboard_filters.py <workbook.xlsx>")
    path = Path(sys.argv[1]).resolve()
    results = verify_filter_combination(path)
    print("Dashboard filter integration check passed.")
    print(results)


if __name__ == "__main__":
    main()
