"""Recalculate selected CRM dashboard filters in LibreOffice and verify KPIs."""
from __future__ import annotations

import subprocess
import tempfile
from pathlib import Path
import sys

from openpyxl import load_workbook


def _recalculate(path: Path, owner: str, source: str, stage: str) -> dict[str, object]:
    with tempfile.TemporaryDirectory(prefix="crm-dashboard-filter-check-") as temp:
        root = Path(temp)
        modified_dir = root / "modified"
        recalculated_dir = root / "recalculated"
        modified_dir.mkdir()
        recalculated_dir.mkdir()
        modified_path = modified_dir / "CRM_Dashboard_Filter_Check.xlsx"

        workbook = load_workbook(path)
        dashboard = workbook["Dashboard"]
        dashboard["A6"] = "All"
        dashboard["D6"] = owner
        dashboard["G6"] = source
        dashboard["J6"] = stage
        workbook.save(modified_path)

        result = subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "xlsx",
             "--outdir", str(recalculated_dir), str(modified_path)],
            check=True, capture_output=True, text=True,
        )
        recalculated_path = recalculated_dir / modified_path.name
        if not recalculated_path.exists():
            raise RuntimeError(
                "LibreOffice did not create a recalculated workbook. "
                f"stdout={result.stdout!r}; stderr={result.stderr!r}"
            )

        checked = load_workbook(recalculated_path, data_only=True)
        values = checked["Dashboard"]
        return {
            "total_leads": values["A9"].value,
            "qualified_leads": values["D9"].value,
            "open_pipeline_value": values["G9"].value,
            "won_deals": values["J9"].value,
            "overdue_tasks": values["M9"].value,
        }


def verify_filter_combinations(workbook_path: Path) -> dict[str, dict[str, object]]:
    """Check owner/source filters and then a specific Deal Stage selection."""
    scenarios = {
        "owner_source": {
            "owner": "Alex", "source": "Website", "stage": "All",
            "expected": {
                "total_leads": 3, "qualified_leads": 2,
                "open_pipeline_value": 49000, "won_deals": 1,
                "overdue_tasks": 2,
            },
        },
        "owner_source_stage": {
            "owner": "Alex", "source": "Website", "stage": "Proposal",
            "expected": {
                "total_leads": 1, "qualified_leads": 1,
                "open_pipeline_value": 18500, "won_deals": 0,
                "overdue_tasks": 1,
            },
        },
    }
    results = {}
    for name, scenario in scenarios.items():
        actual = _recalculate(
            workbook_path,
            scenario["owner"],
            scenario["source"],
            scenario["stage"],
        )
        if actual != scenario["expected"]:
            raise AssertionError(
                f"{name} filter results do not match sample-data truth. "
                f"Expected {scenario['expected']}; got {actual}"
            )
        results[name] = actual
    return results


def main() -> None:
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python scripts/verify_dashboard_filters.py <workbook.xlsx>")
    path = Path(sys.argv[1]).resolve()
    print("Dashboard filter integration checks passed.")
    print(verify_filter_combinations(path))


if __name__ == "__main__":
    main()
