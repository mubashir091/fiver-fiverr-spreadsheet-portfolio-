import argparse
import json
from pathlib import Path

import pandas as pd

from excel_template import create_excel_file
from pdf_template import create_pdf_report


def load_input(input_path):
    path = Path(input_path)
    if not path.is_file():
        raise FileNotFoundError(f"Input file not found: {path}")
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path)
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(path)
    raise ValueError("Input must be a .csv, .xlsx or .xls file.")


def generate_project(config_path, input_path, output_dir):
    config_file = Path(config_path)
    if not config_file.is_file():
        raise FileNotFoundError(f"Project config not found: {config_file}")

    with config_file.open("r", encoding="utf-8") as file:
        config = json.load(file)

    required = ["project_slug", "project_name", "description"]
    missing = [key for key in required if not str(config.get(key, "")).strip()]
    if missing:
        raise ValueError(f"Missing required project configuration fields: {missing}")

    project_slug = str(config["project_slug"]).strip()
    if any(char not in "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-_" for char in project_slug):
        raise ValueError("project_slug may contain only letters, numbers, hyphens and underscores.")

    data = load_input(input_path)
    if data.empty:
        raise ValueError("The input dataset contains no data rows.")

    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=True)

    excel_path = output / f"{project_slug}_cleaned.xlsx"
    pdf_path = output / f"{project_slug}_report.pdf"

    create_excel_file(data, str(excel_path))
    create_pdf_report(
        str(config["project_name"]),
        str(config["description"]),
        data,
        str(pdf_path)
    )

    print(f"Excel: {excel_path}")
    print(f"PDF: {pdf_path}")
    return excel_path, pdf_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate a reusable data-cleaning workbook and PDF report.")
    parser.add_argument("--config", required=True, help="Path to the project JSON configuration.")
    parser.add_argument("--input", required=True, help="Path to a .csv, .xlsx or .xls source file.")
    parser.add_argument("--output", required=True, help="Directory for generated files.")
    args = parser.parse_args()
    generate_project(args.config, args.input, args.output)
