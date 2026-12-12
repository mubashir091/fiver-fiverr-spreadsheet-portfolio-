
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    PageBreak,
)


# ---------------------------------------------------------
# DESIGN THEME
# ---------------------------------------------------------

NAVY = colors.HexColor("#1F4E78")
BLUE = colors.HexColor("#D9EAF7")
LIGHT = colors.HexColor("#F2F6FA")
DARK = colors.HexColor("#243447")
GREY = colors.HexColor("#64748B")
WHITE = colors.white


# ---------------------------------------------------------
# TEXT AND TABLE HELPERS
# ---------------------------------------------------------

def safe_text(value):
    """Convert values into safe text for PDF paragraphs."""
    if value is None:
        return ""
    return escape(str(value))


def make_table(data, widths=None, font_size=8):
    """Create a consistently styled professional table."""

    table = Table(
        data,
        colWidths=widths,
        repeatRows=1,
        hAlign="LEFT",
        splitByRow=1,
    )

    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), font_size),
        ("LEADING", (0, 0), (-1, -1), font_size + 2),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, LIGHT]),
    ]))

    return table


# ---------------------------------------------------------
# PAGE HEADER AND FOOTER
# ---------------------------------------------------------

def add_page_number(canvas, document):
    """Add a consistent header and footer to every page."""

    canvas.saveState()

    page_width, page_height = landscape(A4)

    canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
    canvas.setLineWidth(0.5)

    canvas.line(
        18 * mm,
        page_height - 14 * mm,
        page_width - 18 * mm,
        page_height - 14 * mm,
    )

    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(GREY)

    canvas.drawString(
        18 * mm,
        9 * mm,
        "BUSINESS PERFORMANCE REPORT"
    )

    canvas.drawRightString(
        page_width - 18 * mm,
        9 * mm,
        f"Page {document.page}"
    )

    canvas.restoreState()


# ---------------------------------------------------------
# PARAGRAPH AND SUMMARY HELPERS
# ---------------------------------------------------------

def _paragraph(value, style):
    return Paragraph(safe_text(value), style)


def _summary_table(summary, styles):

    rows = [[
        Paragraph("<b>Metric</b>", styles["SmallCell"]),
        Paragraph("<b>Result</b>", styles["SmallCell"]),
    ]]

    for key, value in summary.items():
        rows.append([
            _paragraph(key, styles["SmallCell"]),
            _paragraph(value, styles["SmallCell"]),
        ])

    return make_table(
        rows,
        widths=[105 * mm, 75 * mm],
        font_size=8
    )


# ---------------------------------------------------------
# KPI DASHBOARD
# ---------------------------------------------------------

def _dashboard(summary, report_type, styles):

    if report_type == "sales":

        metrics = [
            ("Total Revenue", "TOTAL REVENUE"),
            ("Total Profit", "TOTAL PROFIT"),
            ("Total Orders", "TOTAL ORDERS"),
            ("Units Sold", "UNITS SOLD"),
        ]

    else:

        metrics = [
            ("Original records", "ORIGINAL RECORDS"),
            ("Exact duplicate records removed", "DUPLICATES REMOVED"),
            ("Final records", "FINAL RECORDS"),
            ("Records flagged for review", "RECORDS FOR REVIEW"),
        ]

    cells = []

    for key, label in metrics:

        value = summary.get(key, 0)

        cells.append(Paragraph(
            f"<b>{safe_text(value)}</b><br/>{safe_text(label)}",
            styles["SmallCell"],
        ))

    dashboard = Table(
        [cells],
        colWidths=[65 * mm] * 4
    )

    dashboard.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), BLUE),
        ("BOX", (0, 0), (-1, -1), 0.8, NAVY),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, WHITE),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 13),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 13),
    ]))

    return dashboard


# ---------------------------------------------------------
# DETAILED DATA TABLE
# ---------------------------------------------------------

def _data_table(data, report_type, styles):

    if data.empty:
        return Paragraph(
            "No data records are available.",
            styles["ReportBody"]
        )

    report_data = data.copy()

    if report_type == "sales":

        preferred = [
            "Order_ID",
            "Order_Date",
            "Customer",
            "Product",
            "Region",
            "Sales_Rep",
            "Quantity",
            "Revenue",
            "Profit",
            "Profit_Margin",
        ]

        columns = [
            column for column in preferred
            if column in report_data.columns
        ]

        report_data = report_data[columns]

    rows = [[
        Paragraph(
            f"<b>{safe_text(column)}</b>",
            styles["SmallCell"]
        )
        for column in report_data.columns
    ]]

    for row in report_data.astype(str).values.tolist():

        rows.append([
            _paragraph(value, styles["SmallCell"])
            for value in row
        ])

    available_width = landscape(A4)[0] - (36 * mm)
    column_count = max(len(report_data.columns), 1)

    widths = [
        available_width / column_count
    ] * column_count

    return make_table(
        rows,
        widths=widths,
        font_size=6 if column_count > 8 else 7
    )


# ---------------------------------------------------------
# MAIN PDF REPORT GENERATOR
# ---------------------------------------------------------

def create_pdf_report(
    title,
    description,
    data,
    output_path,
    summary=None,
    validation_report=None,
    report_type=None,
):
    """
    Generate a professional PDF report
    for customer database or sales projects.
    """

    summary = summary or {}

    if report_type is None:

        report_type = (
            "sales"
            if "sales" in str(title).lower()
            else "customer"
        )

    report_type = str(report_type).lower()

    if report_type not in ("sales", "customer"):
        report_type = "customer"

    document = SimpleDocTemplate(
        output_path,
        pagesize=landscape(A4),
        rightMargin=18 * mm,
        leftMargin=18 * mm,
        topMargin=22 * mm,
        bottomMargin=17 * mm,
    )

    # -----------------------------------------------------
    # REPORT STYLES
    # -----------------------------------------------------

    styles = getSampleStyleSheet()

    styles.add(ParagraphStyle(
        name="ReportTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=23,
        leading=28,
        textColor=NAVY,
        alignment=TA_LEFT,
        spaceAfter=8,
    ))

    styles.add(ParagraphStyle(
        name="SectionHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=13,
        leading=17,
        textColor=NAVY,
        spaceBefore=12,
        spaceAfter=8,
    ))

    styles.add(ParagraphStyle(
        name="ReportBody",
        parent=styles["BodyText"],
        fontSize=9,
        leading=13,
        textColor=DARK,
    ))

    styles.add(ParagraphStyle(
        name="SmallCell",
        parent=styles["BodyText"],
        fontSize=7,
        leading=9,
        alignment=TA_LEFT,
    ))

    elements = []

    # -----------------------------------------------------
    # 1. REPORT INTRODUCTION
    # -----------------------------------------------------

    elements.append(
        _paragraph(title, styles["ReportTitle"])
    )

    elements.append(
        _paragraph(description, styles["ReportBody"])
    )

    elements.append(Spacer(1, 12))

    # -----------------------------------------------------
    # 2. PROJECT OVERVIEW
    # -----------------------------------------------------

    elements.append(Paragraph(
        "Project Overview",
        styles["SectionHeading"]
    ))

    if report_type == "sales":

        overview = (
            "This report presents sales performance results, "
            "revenue and profit statistics, order activity, "
            "and transaction-level information."
        )

        dashboard_heading = "Key Performance Indicators (KPIs)"

    else:

        overview = (
            "This report documents the customer database "
            "cleaning process. It presents processing statistics, "
            "data-quality findings, and the final cleaned records."
        )

        dashboard_heading = "Data Quality Dashboard"

    elements.append(
        _paragraph(overview, styles["ReportBody"])
    )

    # -----------------------------------------------------
    # 3. KPI / DATA QUALITY DASHBOARD
    # -----------------------------------------------------

    elements.append(Paragraph(
        dashboard_heading,
        styles["SectionHeading"]
    ))

    elements.append(
        _dashboard(summary, report_type, styles)
    )

    # -----------------------------------------------------
    # 4. CUSTOMER CLEANING COMPARISON
    # -----------------------------------------------------

    if report_type == "customer":

        elements.append(Paragraph(
            "Before vs After Data Cleaning",
            styles["SectionHeading"]
        ))

        elements.append(_paragraph(
            "These examples show how inconsistent customer "
            "information can be standardized during the "
            "cleaning process.",
            styles["ReportBody"],
        ))

        comparison_data = [
            [
                Paragraph("<b>Field</b>", styles["SmallCell"]),
                Paragraph("<b>Before Cleaning</b>", styles["SmallCell"]),
                Paragraph("<b>After Cleaning</b>", styles["SmallCell"]),
            ],
            [
                _paragraph("Customer Name", styles["SmallCell"]),
                _paragraph("  JOHN smith  ", styles["SmallCell"]),
                _paragraph("John Smith", styles["SmallCell"]),
            ],
            [
                _paragraph("Email", styles["SmallCell"]),
                _paragraph("JOHN@EXAMPLE.COM ", styles["SmallCell"]),
                _paragraph("john@example.com", styles["SmallCell"]),
            ],
            [
                _paragraph("City", styles["SmallCell"]),
                _paragraph("  lahore  ", styles["SmallCell"]),
                _paragraph("Lahore", styles["SmallCell"]),
            ],
            [
                _paragraph("Date", styles["SmallCell"]),
                _paragraph("2026-01-05", styles["SmallCell"]),
                _paragraph("05-Jan-2026", styles["SmallCell"]),
            ],
        ]

        elements.append(make_table(
            comparison_data,
            widths=[45 * mm, 65 * mm, 65 * mm],
            font_size=8,
        ))

    # -----------------------------------------------------
    # 5. SUMMARY STATISTICS
    # -----------------------------------------------------

    if report_type == "sales":
        summary_heading = "Sales Summary"
    else:
        summary_heading = "Data Cleaning Summary"

    elements.append(Paragraph(
        summary_heading,
        styles["SectionHeading"]
    ))

    if summary:

        elements.append(
            _summary_table(summary, styles)
        )

    else:

        elements.append(Paragraph(
            "No summary statistics were supplied.",
            styles["ReportBody"]
        ))

    # -----------------------------------------------------
    # 6. CUSTOMER VALIDATION FINDINGS
    # -----------------------------------------------------

    if report_type == "customer":

        elements.append(Paragraph(
            "Validation Report",
            styles["SectionHeading"]
        ))

        if (
            validation_report is not None
            and not validation_report.empty
        ):

            validation_rows = [[
                Paragraph(
                    f"<b>{safe_text(column)}</b>",
                    styles["SmallCell"]
                )
                for column in validation_report.columns
            ]]

            for row in validation_report.astype(str).values.tolist():

                validation_rows.append([
                    _paragraph(value, styles["SmallCell"])
                    for value in row
                ])

            elements.append(
                make_table(validation_rows, font_size=7)
            )

        else:

            elements.append(Paragraph(
                "No records were flagged for review.",
                styles["ReportBody"]
            ))

    # -----------------------------------------------------
    # 7. DETAILED DATA
    # -----------------------------------------------------

    elements.append(PageBreak())

    if report_type == "sales":
        detail_heading = "Sales Transaction Details"
    else:
        detail_heading = "Cleaned Customer Database"

    elements.append(Paragraph(
        detail_heading,
        styles["SectionHeading"]
    ))

    if report_type == "sales":

        elements.append(_paragraph(
            "The table below contains the key fields used "
            "in the sales analysis.",
            styles["ReportBody"],
        ))

    else:

        elements.append(_paragraph(
            f"Final dataset contains {len(data)} cleaned records.",
            styles["ReportBody"],
        ))

    elements.append(Spacer(1, 8))

    elements.append(
        _data_table(data, report_type, styles)
    )

    # -----------------------------------------------------
    # 8. FINAL REPORT NOTE
    # -----------------------------------------------------

    elements.append(Spacer(1, 14))

    if report_type == "sales":

        note_heading = "Reporting Note"

        note = (
            "This report is based on the supplied sales dataset. "
            "Review the source records and business definitions "
            "before using the results for financial or "
            "operational decisions."
        )

    else:

        note_heading = "Quality Note"

        note = (
            "Records identified by the validation process "
            "should be reviewed before the database is used "
            "for business operations. Automated cleaning does "
            "not guarantee that every original customer detail "
            "is accurate."
        )

    elements.append(Paragraph(
        note_heading,
        styles["SectionHeading"]
    ))

    elements.append(
        _paragraph(note, styles["ReportBody"])
    )

    # -----------------------------------------------------
    # BUILD PDF
    # -----------------------------------------------------

    document.build(
        elements,
        onFirstPage=add_page_number,
        onLaterPages=add_page_number,
    )

    return output_path
