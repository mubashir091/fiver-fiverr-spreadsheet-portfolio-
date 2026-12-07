import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from openpyxl import load_workbook


def read_visual_parts(path):
    with zipfile.ZipFile(path, "r") as archive:
        return {
            name: archive.read(name)
            for name in archive.namelist()
            if (name.startswith("xl/charts/") or name.startswith("xl/drawings/"))
            and not name.endswith("/")
        }


def restore_visual_parts(recalculated_path, original_visual_parts, output_path):
    """Restore authored chart and drawing XML after LibreOffice recalculates formulas.

    LibreOffice recalculates formula caches correctly but can rewrite named chart
    references and drawing anchors/sizes. Keep recalculated worksheet XML and
    restore the original chart/drawing package parts.
    """
    with zipfile.ZipFile(recalculated_path, "r") as source:
        source_names = set(source.namelist())
        missing_visual_parts = set(original_visual_parts) - source_names
        if missing_visual_parts:
            raise RuntimeError(
                "LibreOffice removed original chart/drawing parts. "
                f"Missing={sorted(missing_visual_parts)}"
            )

        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                payload = original_visual_parts.get(item.filename)
                if payload is None:
                    payload = source.read(item.filename)
                target.writestr(item, payload)


def verify_chart_definitions(path):
    workbook = load_workbook(path, data_only=False, read_only=False)
    try:
        dashboard = workbook["Dashboard"]
        if len(dashboard._charts) != 2:
            raise RuntimeError(
                f"Expected 2 dashboard charts after recalculation; found {len(dashboard._charts)}"
            )
        product_chart = dashboard._charts[1]
        if not product_chart.series or product_chart.series[0].val is None:
            raise RuntimeError("Product chart lost its value series during recalculation.")
        if product_chart.series[0].val.numRef is None:
            raise RuntimeError("Product chart value reference is missing after recalculation.")
        if product_chart.series[0].val.numRef.f != "'Chart Data'!$B$2:$B$11":
            raise RuntimeError("Product chart revenue cell range was not preserved.")
        if product_chart.series[0].cat is None or product_chart.series[0].cat.strRef is None:
            raise RuntimeError("Product chart category reference is missing after recalculation.")
        if product_chart.series[0].cat.strRef.f != "'Chart Data'!$A$2:$A$11":
            raise RuntimeError("Product chart category cell range was not preserved.")
        if product_chart.visible_cells_only:
            raise RuntimeError("Product chart must include its hidden helper-sheet data.")
        if workbook["Chart Data"].sheet_state != "hidden":
            raise RuntimeError("Chart Data helper sheet should remain hidden.")
        if not workbook["Product Analysis"].column_dimensions["F"].hidden:
            raise RuntimeError("Product Analysis chart-rank helper column should remain hidden.")
        for chart_number, chart in enumerate(dashboard._charts, start=1):
            # Drawing extents are stored in EMUs; chart.width/height report defaults
            # when charts are reloaded and do not reflect the saved drawing size.
            width_cm = chart.anchor.ext.cx / 360000
            height_cm = chart.anchor.ext.cy / 360000
            if abs(width_cm - 13.2) > 0.01 or abs(height_cm - 8) > 0.01:
                raise RuntimeError(
                    f"Dashboard chart {chart_number} dimensions changed: "
                    f"{width_cm} x {height_cm} cm"
                )
    finally:
        workbook.close()


def main():
    if len(sys.argv) != 2:
        raise SystemExit("Usage: recalculate_xlsx.py WORKBOOK.xlsx")
    workbook_path = Path(sys.argv[1]).resolve()
    if not workbook_path.is_file():
        raise FileNotFoundError(workbook_path)

    with tempfile.TemporaryDirectory(prefix="xlsx-recalc-") as temp_dir:
        temp_path = Path(temp_dir)
        original_visual_parts = read_visual_parts(workbook_path)
        if not original_visual_parts:
            raise RuntimeError("The source workbook contains no embedded chart XML.")

        output_dir = temp_path / "recalculated"
        output_dir.mkdir()
        profile_dir = temp_path / "lo-profile"
        command = [
            "libreoffice",
            "--headless",
            "-env:UserInstallation=" + profile_dir.as_uri(),
            "--convert-to",
            "xlsx",
            "--outdir",
            str(output_dir),
            str(workbook_path),
        ]
        result = subprocess.run(command, capture_output=True, text=True, timeout=180)
        converted = output_dir / workbook_path.name
        if result.returncode != 0 or not converted.is_file():
            raise RuntimeError(
                "LibreOffice recalculation failed. "
                + result.stdout + "\n" + result.stderr
            )

        check = load_workbook(converted, data_only=True, read_only=True)
        required = {
            "Dashboard": ["A9", "C9", "E9", "G9", "A13", "C13", "E13"],
            "Monthly Trends": ["B2", "C2"],
            "Product Analysis": ["B2", "C2"],
        }
        missing = []
        for sheet_name, cells in required.items():
            for cell_ref in cells:
                if check[sheet_name][cell_ref].value is None:
                    missing.append(sheet_name + "!" + cell_ref)
        check.close()
        if missing:
            raise RuntimeError("Formula results are still blank: " + ", ".join(missing))

        restored = temp_path / workbook_path.name
        restore_visual_parts(converted, original_visual_parts, restored)
        verify_chart_definitions(restored)

        # Replace the original only after formula caches and chart references pass.
        workbook_path.write_bytes(restored.read_bytes())

    print(
        "Recalculated formula caches, preserved chart definitions and drawing sizes, "
        "and verified compact Top 10 product-chart references: " + str(workbook_path)
    )


if __name__ == "__main__":
    main()
