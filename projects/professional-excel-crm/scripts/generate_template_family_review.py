"""Generate a representative review workbook for reusable worksheet templates."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from template.design_system import PALETTE, style_header, style_note, solid_fill
from template.workbook_templates import (
    build_data_entry_template,
    build_form_template,
    build_report_template,
)

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "review-output"
OUTPUT.mkdir(exist_ok=True)
TARGET = OUTPUT / "Reusable_Template_Family_Review.xlsx"


def build_review_workbook():
    wb = Workbook()
    leads = wb.active
    leads.title = "Data Entry"

    result = build_data_entry_template(
        leads,
        "LEAD REGISTER",
        "A practical example of a client-ready CRM data-entry worksheet",
        ["Lead ID", "Lead Name", "Company", "Source", "Status", "Owner",
         "Estimated Value", "Age (Days)"],
        rows=12,
        input_columns=["Lead Name", "Company", "Source", "Status", "Owner",
                       "Estimated Value"],
        formula_columns=["Age (Days)"],
        required_columns=["Lead Name", "Company", "Source"],
        table_name="tblReviewLeads",
        instructions="Enter information in cream cells. Blue cells are calculated. Fields marked as required should be completed.",
        column_widths={
            "Lead ID": 13, "Lead Name": 21, "Company": 22, "Source": 16,
            "Status": 17, "Owner": 16, "Estimated Value": 19, "Age (Days)": 14,
        },
    )
    sample_rows = [
        ["LD-1001", "Ayesha Khan", "Northstar Retail", "Website", "Qualified", "Alex", 18500, 12],
        ["LD-1002", "Hamza Ali", "Cedar Foods", "Referral", "Contacted", "Mina", 9200, 7],
        ["LD-1003", "Sara Ahmed", "Brightline Studio", "Event", "New", "Alex", 6400, 2],
        ["LD-1004", "Bilal Shah", "Urban Supply", "Website", "Proposal", "Omar", 24000, 19],
        ["LD-1005", "Noor Malik", "Greenfield Market", "Referral", "Qualified", "Mina", 12750, 9],
        ["LD-1006", "Zain Raza", "Peak Digital", "LinkedIn", "Contacted", "Omar", 15800, 5],
    ]
    for row_index, values in enumerate(sample_rows, result["first_data_row"]):
        for col_index, value in enumerate(values, 1):
            if col_index == 8:
                leads.cell(row_index, col_index, f"=TODAY()-DATE(2026,12,{max(1,12-(row_index-result['first_data_row']))})")
            else:
                leads.cell(row_index, col_index, value)
    leads.auto_filter.ref = leads.tables["tblReviewLeads"].ref
    leads.sheet_properties.pageSetUpPr.fitToPage = True

    report = wb.create_sheet("Report")
    report_data = [
        ["LD-1001", "Ayesha Khan", "Qualified", "Website", "Alex", 18500],
        ["LD-1002", "Hamza Ali", "Contacted", "Referral", "Mina", 9200],
        ["LD-1003", "Sara Ahmed", "New", "Event", "Alex", 6400],
        ["LD-1004", "Bilal Shah", "Proposal", "Website", "Omar", 24000],
        ["LD-1005", "Noor Malik", "Qualified", "Referral", "Mina", 12750],
        ["LD-1006", "Zain Raza", "Contacted", "LinkedIn", "Omar", 15800],
    ]
    report_first_row = 13
    report_last_row = report_first_row + len(report_data) - 1
    report_result = build_report_template(
        report,
        "LEAD GENERATION PERFORMANCE",
        "Sample management report | Illustrative records only",
        8,
        [
            {"label": "Total Leads", "value": f"=COUNTA(A{report_first_row}:A{report_last_row})", "number_format": "0"},
            {"label": "Qualified Leads", "value": f'=COUNTIF(C{report_first_row}:C{report_last_row},"Qualified")', "number_format": "0"},
            {"label": "Pipeline Value", "value": f"=SUM(F{report_first_row}:F{report_last_row})", "number_format": '$#,##0'},
            {"label": "Average Lead Value", "value": f"=AVERAGE(F{report_first_row}:F{report_last_row})", "number_format": '$#,##0'},
        ],
        [
            {
                "title": "LEAD PERFORMANCE DETAIL",
                "description": "A compact record-level view that supports the KPI summary above.",
                "headers": ["Lead ID", "Lead Name", "Status", "Source", "Owner", "Estimated Value"],
                "table_name": "tblReviewReport",
                "rows": len(report_data),
            },
            {
                "title": "MANAGEMENT OBSERVATIONS",
                "description": "Use this space for concise, evidence-based findings and recommended next actions.",
            },
        ],
        period_label="Reporting period: 1–12 December 2026",
    )
    for r, values in enumerate(report_data, report_first_row):
        for c, value in enumerate(values, 1):
            report.cell(r, c, value)
    insight_row = report_result["section_rows"]["MANAGEMENT OBSERVATIONS"] + 3
    report.cell(insight_row, 1, "Example insight")
    report.cell(insight_row, 1).font = Font(name="Aptos", size=10, bold=True, color=PALETTE["navy"])
    report.merge_cells(start_row=insight_row, start_column=2,
                       end_row=insight_row + 1, end_column=8)
    insight = report.cell(insight_row, 2)
    insight.value = "Website leads carry the largest estimated value in this small sample. Review conversion quality before increasing channel spend."
    style_note(insight)
    insight.alignment = Alignment(wrap_text=True, vertical="top")
    for col, width in {"A": 20, "B": 21, "C": 17, "D": 17, "E": 15, "F": 17, "G": 16, "H": 16}.items():
        report.column_dimensions[col].width = width
    report.row_dimensions[insight_row].height = 28
    report.row_dimensions[insight_row + 1].height = 28
    report_result["last_row"]

    form = wb.create_sheet("Form")
    form_result = build_form_template(
        form,
        "NEW LEAD INTAKE",
        "A guided form for capturing consistent lead information",
        [
            {"label": "Lead Name", "required": True, "group": "CONTACT DETAILS",
             "help": "Enter the person's or organization's preferred name."},
            {"label": "Company", "required": True, "type": "text"},
            {"label": "Email Address", "type": "text",
             "help": "Use a valid business email address. Format checking can be added by the project."},
            {"label": "Lead Source", "required": True,
             "options": ["Website", "Referral", "Event", "LinkedIn", "Other"]},
            {"label": "Estimated Value", "type": "decimal"},
            {"label": "Assigned Owner", "options": ["Alex", "Mina", "Omar"]},
            {"label": "Next Follow-up Date", "type": "date"},
            {"label": "Priority", "group": "FOLLOW-UP PLAN",
             "options": ["High", "Normal", "Low"], "default": "Normal"},
            {"label": "Initial Notes", "help": "Record the client's needs and agreed next step."},
        ],
        end_column=6,
        instructions="Complete required fields marked with *. Use dropdowns where available. This is a sample intake form, not a connected submission workflow.",
    )
    for col, width in {"A": 25, "B": 20, "C": 17, "D": 17, "E": 17, "F": 17}.items():
        form.column_dimensions[col].width = width
    for row in range(5, form_result["last_row"] + 1):
        form.row_dimensions[row].height = max(form.row_dimensions[row].height or 0, 25)

    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.center.text = "Illustrative template review — not a live CRM"
        ws.oddFooter.right.text = "Page &P of &N"

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(TARGET)
    return TARGET


if __name__ == "__main__":
    print(build_review_workbook())
