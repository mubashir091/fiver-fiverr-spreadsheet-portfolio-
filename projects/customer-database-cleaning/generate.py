
import os
import sys
import pandas as pd

# ==========================================
# PROJECT PATHS
# ==========================================

ROOT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "../../")
)

TEMPLATE_DIR = os.path.join(ROOT_DIR, "template")
sys.path.insert(0, TEMPLATE_DIR)

from excel_template import create_excel_file
from pdf_template import create_pdf_report
from portfolio_showcase import create_portfolio_showcase


# Set True for DD/MM/YYYY, False for MM/DD/YYYY, or None to flag
# ambiguous slash dates for confirmation instead of guessing.
DATE_DAY_FIRST = None


# ==========================================
# DATA CLEANING FUNCTIONS
# ==========================================

def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def is_ambiguous_numeric_date(value):
    """Return True when a slash date can mean either day/month or month/day."""
    if pd.isna(value):
        return False
    text = str(value).strip()
    parts = text.split("/")
    if len(parts) != 3:
        return False
    try:
        first, second = int(parts[0]), int(parts[1])
        year = int(parts[2])
    except ValueError:
        return False
    return 1 <= first <= 12 and 1 <= second <= 12 and 1 <= year <= 9999


def parse_date(value, day_first=None):
    """Parse unambiguous dates; require an explicit convention for ambiguous dates."""
    if pd.isna(value) or str(value).strip() == "":
        return pd.NaT

    value = str(value).strip()
    if is_ambiguous_numeric_date(value) and day_first is None:
        return pd.NaT

    formats = [
        "%Y-%m-%d",
        "%B %d, %Y",
        "%b %d, %Y"
    ]
    if day_first is True:
        formats.append("%d/%m/%Y")
    elif day_first is False:
        formats.append("%m/%d/%Y")
    elif "/" in value:
        try:
            first, second, _year = [int(part) for part in value.split("/")]
        except ValueError:
            first, second = 0, 0
        if first > 12 and 1 <= second <= 12:
            formats.append("%d/%m/%Y")
        elif second > 12 and 1 <= first <= 12:
            formats.append("%m/%d/%Y")

    for date_format in formats:
        try:
            return pd.to_datetime(value, format=date_format, errors="raise")
        except (ValueError, TypeError):
            continue

    return pd.NaT


def clean_customer_data(data, day_first=None):

    data = data.copy()

    issues = {index: [] for index in data.index}

    required_columns = [
        "Name", "Email", "City", "Date", "Phone"
    ]

    missing_columns = [
        column for column in required_columns
        if column not in data.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing required columns: {missing_columns}"
        )

    # Standardize text
    for field in ["Name", "City"]:
        data[field] = (
            data[field]
            .apply(clean_text)
            .str.title()
        )

    data["Email"] = (
        data["Email"]
        .apply(clean_text)
        .str.lower()
    )

    data["Phone"] = data["Phone"].apply(clean_text)

    # Check missing information
    for field in ["Name", "Email", "City", "Phone"]:
        missing = data[field].eq("")

        for index in data.index[missing]:
            issues[index].append(f"Missing {field}")

    # Validate email format
    email_pattern = (
        r"^[A-Za-z0-9._%+-]+@"
        r"[A-Za-z0-9.-]+\.[A-Za-z]{2,}$"
    )

    invalid_emails = (
        data["Email"].ne("")
        & ~data["Email"].str.fullmatch(email_pattern)
    )

    for index in data.index[invalid_emails]:
        issues[index].append("Invalid email format")

    # Standardize dates
    original_dates = data["Date"].copy()
    data["Date"] = original_dates.apply(
        lambda value: parse_date(value, day_first=day_first)
    )
    ambiguous_dates = (
        original_dates.apply(is_ambiguous_numeric_date)
        if day_first is None
        else pd.Series(False, index=data.index)
    )

    missing_dates = (
        original_dates.isna()
        | original_dates.astype(str).str.strip().eq("")
    )

    invalid_dates = ~missing_dates & data["Date"].isna()

    for index in data.index[missing_dates]:
        issues[index].append("Missing Date")

    for index in data.index[invalid_dates & ambiguous_dates]:
        issues[index].append("Ambiguous Date - confirm DD/MM/YYYY or MM/DD/YYYY")

    for index in data.index[invalid_dates & ~ambiguous_dates]:
        issues[index].append("Invalid Date")

    # Preserve unresolved source dates in duplicate keys so distinct ambiguous
    # dates do not collapse to NaT and cause unrelated records to be removed.
    duplicate_check_data = data.copy()
    duplicate_check_data["Date"] = duplicate_check_data["Date"].astype("object")
    unresolved_dates = data["Date"].isna() & ~missing_dates
    duplicate_check_data.loc[unresolved_dates, "Date"] = (
        original_dates.loc[unresolved_dates].apply(clean_text)
    )
    exact_duplicates = duplicate_check_data.duplicated(keep="first")

    for index in data.index[exact_duplicates]:
        issues[index].append("Exact duplicate record")

    # Detect repeated non-empty email addresses
    repeated_emails = (
        data["Email"].ne("")
        & data["Email"].duplicated(keep=False)
    )

    for index in data.index[repeated_emails]:
        issues[index].append("Repeated email address")

    # Detect repeated non-empty phone numbers
    repeated_phones = (
        data["Phone"].ne("")
        & data["Phone"].duplicated(keep=False)
    )

    for index in data.index[repeated_phones]:
        issues[index].append("Repeated phone number")

    # Create validation report
    report_rows = []

    for index, row_issues in issues.items():
        if row_issues:
            report_rows.append({
                "Row Number": index + 2,
                "Customer Name": data.loc[index, "Name"],
                "Email": data.loc[index, "Email"],
                "Phone": data.loc[index, "Phone"],
                "City": data.loc[index, "City"],
                "Issues": "; ".join(row_issues)
            })

    validation_report = pd.DataFrame(
        report_rows,
        columns=[
            "Row Number",
            "Customer Name",
            "Email",
            "Phone",
            "City",
            "Issues"
        ]
    )

    # Remove exact duplicates only.
    # Repeated email/phone records remain for manual review.
    cleaned_data = (
        data.loc[~exact_duplicates]
        .reset_index(drop=True)
    )

    # Summary
    summary = {
        "Original records": len(data),
        "Exact duplicate records removed": int(exact_duplicates.sum()),
        "Records with repeated emails": int(repeated_emails.sum()),
        "Records with repeated phone numbers": int(repeated_phones.sum()),
        "Final records": len(cleaned_data),
        "Records flagged for review": len(validation_report),
        "Missing names": sum(
            "Missing Name" in item for item in issues.values()
        ),
        "Missing emails": sum(
            "Missing Email" in item for item in issues.values()
        ),
        "Missing cities": sum(
            "Missing City" in item for item in issues.values()
        ),
        "Missing phones": sum(
            "Missing Phone" in item for item in issues.values()
        ),
        "Invalid emails": int(invalid_emails.sum()),
        "Invalid dates": int((invalid_dates & ~ambiguous_dates).sum()),
        "Ambiguous dates": int((invalid_dates & ambiguous_dates).sum())
    }

    return cleaned_data, validation_report, summary


# ==========================================
# PROJECT EXECUTION
# ==========================================

def main():

    print("\nCUSTOMER DATABASE CLEANING PROJECT")
    print("=" * 45)

    project_dir = os.path.dirname(__file__)

    input_file = os.path.join(
        project_dir,
        "sample_data",
        "customers.csv"
    )

    output_dir = os.path.join(ROOT_DIR, "output", "Excel")
    pdf_dir = os.path.join(ROOT_DIR, "output", "PDF")

    os.makedirs(output_dir, exist_ok=True)
    os.makedirs(pdf_dir, exist_ok=True)

    print("\nReading original customer dataset...")

    data = pd.read_csv(
        input_file,
        dtype={"Phone": str}
    )

    print(f"Records imported: {len(data)}")

    print("\nCleaning and validating records...")

    cleaned_data, validation_report, summary = (
        clean_customer_data(data, day_first=DATE_DAY_FIRST)
    )

    # Generate Excel workbook
    excel_path = os.path.join(
        output_dir,
        "customer_database_cleaned.xlsx"
    )

    create_excel_file(
        cleaned_data,
        excel_path,
        raw_data=data,
        validation_report=validation_report,
        summary=summary
    )

    # Generate PDF report
    pdf_path = os.path.join(
        pdf_dir,
        "customer_database_report.pdf"
    )

    create_pdf_report(
        "Customer Database Cleaning",
        "Professional customer data cleaning and quality assessment.",
        cleaned_data,
        pdf_path,
        summary=summary,
        validation_report=validation_report
    )

    # Generate portfolio showcase
    showcase_path = os.path.join(
        pdf_dir,
        "customer_database_portfolio_showcase.pdf"
    )

    create_portfolio_showcase(
        summary,
        showcase_path
    )

    # Save validation report as CSV
    validation_path = os.path.join(
        output_dir,
        "customer_database_validation.csv"
    )

    validation_report.to_csv(
        validation_path,
        index=False
    )

    # Display summary
    print("\n" + "=" * 45)
    print("DATA CLEANING SUMMARY")
    print("=" * 45)

    for label, value in summary.items():
        print(f"{label}: {value}")

    print("\nPROJECT OUTPUTS")
    print("=" * 45)
    print(f"Excel: {excel_path}")
    print(f"PDF: {pdf_path}")
    print(f"Validation: {validation_path}")

    print("\nCleaning process completed successfully!")


if __name__ == "__main__":
    main()
