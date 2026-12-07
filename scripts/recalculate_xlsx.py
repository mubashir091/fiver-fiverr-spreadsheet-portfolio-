import re
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string
from openpyxl.utils.datetime import to_excel


def read_visual_parts(path):
    with zipfile.ZipFile(path, "r") as archive:
        return {
            name: archive.read(name)
            for name in archive.namelist()
            if (name.startswith("xl/charts/") or name.startswith("xl/drawings/"))
            and not name.endswith("/")
        }


CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _values_for_chart_formula(formula, workbook):
    """Resolve a simple same-workbook chart range into cached cell values."""
    match = re.fullmatch(
        r"'((?:[^']|'')+)'!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?",
        formula or "",
    )
    if not match:
        raise RuntimeError(f"Unsupported chart source formula: {formula!r}")

    sheet_name = match.group(1).replace("''", "'")
    min_col = column_index_from_string(match.group(2))
    min_row = int(match.group(3))
    max_col = column_index_from_string(match.group(4) or match.group(2))
    max_row = int(match.group(5) or match.group(3))
    sheet = workbook[sheet_name]

    result = []
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            cell = sheet.cell(row, col)
            result.append((cell.value, cell.number_format))
    return result


def _make_chart_cache(reference, workbook, cache_kind):
    formula_node = reference.find(f"{{{CHART_NS}}}f")
    if formula_node is None or not formula_node.text:
        raise RuntimeError("Chart reference is missing its source formula.")

    values = _values_for_chart_formula(formula_node.text, workbook)
    cache_tag = "numCache" if cache_kind == "number" else "strCache"
    cache = ET.Element(f"{{{CHART_NS}}}{cache_tag}")

    if cache_kind == "number":
        format_code = next((fmt for value, fmt in values if value is not None), "General")
        ET.SubElement(cache, f"{{{CHART_NS}}}formatCode").text = format_code

    ET.SubElement(cache, f"{{{CHART_NS}}}ptCount", {"val": str(len(values))})
    for index, (value, _) in enumerate(values):
        if value is None:
            continue
        if cache_kind == "number":
            if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
                value = to_excel(value, workbook.epoch)
            try:
                text_value = str(float(value))
            except (TypeError, ValueError):
                continue
        else:
            text_value = str(value)

        point = ET.SubElement(cache, f"{{{CHART_NS}}}pt", {"idx": str(index)})
        ET.SubElement(point, f"{{{CHART_NS}}}v").text = text_value

    return cache


def add_chart_caches(chart_xml, workbook):
    """Embed current chart values while retaining live worksheet references."""
    ET.register_namespace("", CHART_NS)
    ET.register_namespace("a", DRAWING_NS)
    root = ET.fromstring(chart_xml)

    for reference in root.iter(f"{{{CHART_NS}}}numRef"):
        for old in list(reference):
            if old.tag == f"{{{CHART_NS}}}numCache":
                reference.remove(old)
        reference.append(_make_chart_cache(reference, workbook, "number"))

    for reference in root.iter(f"{{{CHART_NS}}}strRef"):
        for old in list(reference):
            if old.tag == f"{{{CHART_NS}}}strCache":
                reference.remove(old)
        reference.append(_make_chart_cache(reference, workbook, "string"))

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def restore_visual_parts(recalculated_path, original_visual_parts, output_path, cached_workbook):
    """Restore authored drawing XML and add cached chart values after recalculation."""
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
                elif (
                    item.filename.startswith("xl/charts/chart")
                    and item.filename.endswith(".xml")
                ):
                    payload = add_chart_caches(payload, cached_workbook)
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
        if not product_chart.visible_cells_only:
            raise RuntimeError("Product chart should use visible helper-sheet data for mobile compatibility.")
        if workbook["Chart Data"].sheet_state != "visible":
            raise RuntimeError("Chart Data helper sheet must remain visible for mobile compatibility.")
        monthly_chart = dashboard._charts[0]
        if monthly_chart.x_axis.axPos != "b" or monthly_chart.y_axis.axPos != "l":
            raise RuntimeError("Monthly column chart axis positions are not mobile-friendly.")
        if product_chart.x_axis.axPos != "l" or product_chart.y_axis.axPos != "b":
            raise RuntimeError("Product bar chart axis positions are not mobile-friendly.")
        for series in monthly_chart.series:
            if series.val.numRef is None or series.val.numRef.numCache is None:
                raise RuntimeError("Monthly chart series is missing its embedded numeric cache.")
            if series.cat.numRef is None or series.cat.numRef.numCache is None:
                raise RuntimeError("Monthly chart categories are missing their embedded numeric cache.")
        if product_chart.series[0].val.numRef.numCache is None:
            raise RuntimeError("Product chart values are missing their embedded numeric cache.")
        if product_chart.series[0].cat.strRef.strCache is None:
            raise RuntimeError("Product chart categories are missing their embedded text cache.")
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
        if missing:
            check.close()
            raise RuntimeError("Formula results are still blank: " + ", ".join(missing))

        restored = temp_path / workbook_path.name
        restore_visual_parts(converted, original_visual_parts, restored, check)
        check.close()
        verify_chart_definitions(restored)

        # Replace the original only after formula caches and chart references pass.
        workbook_path.write_bytes(restored.read_bytes())

    print(
        "Recalculated formula caches, preserved chart definitions and drawing sizes, "
        "and verified compact Top 10 product-chart references: " + str(workbook_path)
    )


if __name__ == "__main__":
    main()
