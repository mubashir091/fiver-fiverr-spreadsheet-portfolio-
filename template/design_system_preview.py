"""Generate a visual workbook preview of all four design families."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font
from design_system import (
    PALETTE, add_table, apply_workbook_theme, data_entry_header,
    dashboard_header, form_header, kpi_card, report_header,
    section_heading, style_chart, style_formula_cell, style_header, style_input_cell,
    style_note, style_status,
)


def build_preview(output_path="output/design_system_preview.xlsx"):
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    dashboard_header(dash, "SALES OVERVIEW", "Illustrative layout • sample figures only", 8)
    kpi_card(dash, "A4:B4", "A5:B6", "Total Revenue", 125000,
             accent=PALETTE["teal"], number_format='"$"#,##0')
    kpi_card(dash, "D4:E4", "D5:E6", "Orders", 248,
             accent=PALETTE["blue"], number_format="#,##0")
    kpi_card(dash, "G4:H4", "G5:H6", "Average Order", "=A5/D5",
             number_format='"$"#,##0.00')
    section_heading(dash, 8, 1, 8, "MONTHLY PERFORMANCE")
    for row in (["Month", "Revenue"], ["Jan", 22000], ["Feb", 28000],
                ["Mar", 31000], ["Apr", 44000]):
        dash.append(row)
    for col, width in {"A":16,"B":15,"C":3,"D":15,"E":15,"F":3,"G":15,"H":15}.items():
        dash.column_dimensions[col].width = width
    chart = BarChart()
    chart.title = "Revenue by month"
    chart.y_axis.title = "Revenue"
    chart.x_axis.title = "Month"
    chart.add_data(Reference(dash, min_col=2, min_row=9, max_row=13), titles_from_data=True)
    chart.set_categories(Reference(dash, min_col=1, min_row=10, max_row=13))
    style_chart(chart, title="Revenue by month", width=13, height=7)
    dash.add_chart(chart, "D9")

    data = wb.create_sheet("Data Entry")
    data_entry_header(data, "CUSTOMER REGISTER", "Yellow = editable input • blue = calculated field.", 6)
    headers = ["Customer ID", "Customer", "City", "Status", "Review Flag"]
    for col, value in enumerate(headers, 1):
        data.cell(4, col, value)
        style_header(data.cell(4, col))
    rows = [
        ["C-1001", "Northwind Traders", "Lahore", "Active"],
        ["C-1002", "Bluebird Retail", "Karachi", "Pending"],
        ["C-1003", "Summit Stores", "Islamabad", "Active"],
    ]
    for row_idx, row in enumerate(rows, 5):
        for col_idx, value in enumerate(row, 1):
            style_input_cell(data.cell(row_idx, col_idx, value))
        style_status(data.cell(row_idx, 4), row[3].lower())
        calc = data.cell(row_idx, 5, f'=IF(D{row_idx}="Active","OK","Review")')
        style_formula_cell(calc)
    add_table(data, "CustomerPreview", "A4:E7")
    data.freeze_panes = "A5"
    for col, width in {"A":17,"B":25,"C":17,"D":15,"E":17}.items():
        data.column_dimensions[col].width = width

    report = wb.create_sheet("Report")
    report_header(report, "MONTHLY MANAGEMENT REPORT", "Reporting period: April • Illustrative sample", 6)
    section_heading(report, 4, 1, 6, "EXECUTIVE SUMMARY")
    report.merge_cells("A5:F6")
    report["A5"] = "Revenue increased across the sample period. Review margins and operating costs before making decisions."
    style_note(report["A5"], emphasis=True)
    section_heading(report, 8, 1, 4, "PERFORMANCE SUMMARY")
    for col, value in enumerate(["Metric", "Current", "Prior", "Change"], 1):
        report.cell(9, col, value)
        style_header(report.cell(9, col))
    for row_idx, row in enumerate([
        ["Revenue", 44000, 31000, 13000],
        ["Orders", 84, 72, 12],
        ["Returns", 3, 5, -2],
    ], 10):
        for col_idx, value in enumerate(row, 1):
            report.cell(row_idx, col_idx, value)
    add_table(report, "ReportPreview", "A9:D12")
    section_heading(report, 14, 1, 6, "REVIEW NOTES")
    report.merge_cells("A15:F16")
    report["A15"] = "Use this area for context, assumptions, exceptions and recommended next actions."
    style_note(report["A15"])
    report.column_dimensions["A"].width = 22
    for col in "BCD":
        report.column_dimensions[col].width = 16

    form = wb.create_sheet("Form & Workflow")
    form_header(form, "EXPENSE CLAIM FORM", "Complete required fields, then submit for review.", 6)
    section_heading(form, 4, 1, 6, "CLAIM DETAILS")
    fields = [("Employee name *", "Enter name"), ("Claim date *", "Enter date"),
              ("Expense category *", "Choose category"), ("Amount *", "Enter amount"),
              ("Business purpose *", "Brief explanation")]
    for row_idx, (label, hint) in enumerate(fields, 5):
        label_cell = form.cell(row_idx, 1, label)
        label_cell.font = Font(name="Aptos", size=10, bold=True, color=PALETTE["ink"])
        form.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=5)
        style_input_cell(form.cell(row_idx, 2, hint))
    section_heading(form, 12, 1, 6, "REVIEW STATUS")
    form["A13"] = "Status"
    form["B13"] = "Pending review"
    style_status(form["B13"], "pending")
    form["A15"] = "Note"
    form.merge_cells("B15:F16")
    form["B15"] = "This sample illustrates visual structure only. Add project-specific validation and approval logic separately."
    style_note(form["B15"])
    form.column_dimensions["A"].width = 22
    for col in "BCDEF":
        form.column_dimensions[col].width = 17

    apply_workbook_theme(
        wb,
        dashboard_sheets=("Dashboard",),
        data_sheets=("Data Entry",),
        report_sheets=("Report",),
        guide_sheets=("Form & Workflow",),
    )
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.sheet_view.zoomScale = 90
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


if __name__ == "__main__":
    print(build_preview())
