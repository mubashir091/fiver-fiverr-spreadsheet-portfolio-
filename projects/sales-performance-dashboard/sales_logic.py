from datetime import datetime
import math


def parse_finite_number(value, field, row_number):
    """Parse a finite numeric CSV value and report its source row on failure."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        raise ValueError(f"Invalid {field} on CSV row {row_number}.")
    if not math.isfinite(number):
        raise ValueError(f"Non-finite {field} on CSV row {row_number}.")
    return number


def count_distinct_orders(rows, *, start_date=None, end_date=None, product=None, region=None, sales_rep=None, group_field=None, group_value=None, month_start=None, month_end=None):
    """Count unique Order_ID values after applying row-level filters."""
    matched = set()
    for row in rows:
        order_id = str(row.get("Order_ID", "")).strip()
        if not order_id:
            continue
        order_date = row.get("Order_Date")
        if isinstance(order_date, datetime):
            order_date = order_date.date()
        if start_date is not None and order_date < start_date:
            continue
        if end_date is not None and order_date > end_date:
            continue
        if month_start is not None and order_date < month_start:
            continue
        if month_end is not None and order_date >= month_end:
            continue
        if product is not None and row.get("Product") != product:
            continue
        if region is not None and row.get("Region") != region:
            continue
        if sales_rep is not None and row.get("Sales_Rep") != sales_rep:
            continue
        if group_field is not None and row.get(group_field) != group_value:
            continue
        matched.add(order_id)
    return len(matched)


def build_distinct_order_formula(order_range, criteria_pairs, match_conditions):
    """Build a SUMPRODUCT/COUNTIFS distinct-order formula for Excel and WPS."""
    countifs_args = [order_range, order_range]
    for criteria_range, criterion in criteria_pairs:
        countifs_args.extend([criteria_range, criterion])
    conditions = "*".join("(" + condition + ")" for condition in match_conditions)
    return "=SUMPRODUCT(" + conditions + "*IFERROR(1/COUNTIFS(" + ",".join(countifs_args) + "),0))"

