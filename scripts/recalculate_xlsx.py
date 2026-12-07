import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from openpyxl import load_workbook


def read_chart_parts(path):
    with zipfile.ZipFile(path, "r") as archive:
        return {
            name: archive.read(name)
            for name in archive.namelist()
            if name.startswith("xl/charts/") and name.endswith(".xml")
        }


def restore_chart_parts(recalculated_path, original_chart_parts, output_path):
    """Restore authored chart XML after LibreOffice recalculates worksheet formulas.

    LibreOffice recalculates formula caches correctly but can rewrite chart series
    references that use workbook-defined dynamic names. Keep the recalculated
    worksheet XML and restore only the original chart definitions.
    """
    with zipfile.ZipFile(recalculated_path, "r") as source:
        source_names = set(source.namelist())
        recalculated_chart_names = {
            name for name in source_names
            if name.startswith("xl/charts/") and name.endswith(".xml")
        }
        if recalculated_chart_names != set(original_chart_parts):
            raise RuntimeError(
                "Chart parts changed during LibreOffice conversion. "
                f"Original={sorted(original_chart_parts)}, "
                f"recalculated={sorted(recalculated_chart_names)}"
            )

        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                payload = original_chart_parts.get(item.filename)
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
        if product_chart.series[0].val.numRef.f != "ProductChartRevenue":
            raise RuntimeError("Product chart revenue named-range reference was not preserved.")
        if product_chart.series[0].cat is None or product_chart.series[0].cat.strRef is None:
            raise RuntimeError("Product chart category reference is missing after recalculation.")
        if product_chart.series[0].cat.strRef.f != "ProductChartCategories":
            raise RuntimeError("Product chart category named-range reference was not preserved.")
        for name in ("ProductChartRevenue", "ProductChartCategories"):
            if name not in workbook.defined_names:
                raise RuntimeError(f"Missing workbook-defined chart range: {name}")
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
        original_chart_parts = read_chart_parts(workbook_path)
        if not original_chart_parts:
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
        restore_chart_parts(converted, original_chart_parts, restored)
        verify_chart_definitions(restored)

        # Replace the original only after formula caches and chart references pass.
        workbook_path.write_bytes(restored.read_bytes())

    print(
        "Recalculated formula caches, preserved both chart definitions, "
        "and verified dynamic product-chart references: " + str(workbook_path)
    )


if __name__ == "__main__":
    main()
