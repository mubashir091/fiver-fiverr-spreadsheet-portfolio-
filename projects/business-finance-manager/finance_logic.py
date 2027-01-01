from collections import defaultdict
from datetime import date, datetime
import re

def normalize_report_date(value):
    """Normalize Excel date/datetime values to date-only values for comparisons."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def summarize_transactions(rows, year, start_date=None, end_date=None, category="All", inventory_category="Inventory"):
    if isinstance(start_date, datetime): start_date = start_date.date()
    if isinstance(end_date, datetime): end_date = end_date.date()
    if start_date is not None and not isinstance(start_date, date):
        raise ValueError("Dashboard start date must be a valid date.")
    if end_date is not None and not isinstance(end_date, date):
        raise ValueError("Dashboard end date must be a valid date.")
    if start_date and end_date and start_date > end_date:
        raise ValueError("Dashboard start date must be on or before the end date.")
    totals={"income":0.0,"expenses":0.0}; monthly=defaultdict(lambda:[0.0,0.0])
    for row in rows:
        if not row or len(row) < 5: continue
        dt,kind,cat,description,amount,*rest=row
        if not isinstance(dt,(date,datetime)) or isinstance(amount,bool) or not isinstance(amount,(int,float)) or amount < 0 or dt.year!=int(year): continue
        current=dt.date() if isinstance(dt,datetime) else dt
        if start_date and current<start_date: continue
        if end_date and current>end_date: continue
        if category not in ("All",None,"") and cat!=category: continue
        if kind=="Income": totals["income"]+=float(amount); monthly[dt.month][0]+=float(amount)
        elif kind=="Expense" and cat!=inventory_category:
            totals["expenses"]+=float(amount); monthly[dt.month][1]+=float(amount)
    return totals,monthly

def summarize_inventory_cogs(rows, year, start_date=None, end_date=None, category="All", sales_category="Sales"):
    """Calculate monthly sale COGS from chronological weighted-average inventory movements."""
    if isinstance(start_date, datetime): start_date=start_date.date()
    if isinstance(end_date, datetime): end_date=end_date.date()
    if start_date is not None and not isinstance(start_date,date):
        raise ValueError("Dashboard start date must be a valid date.")
    if end_date is not None and not isinstance(end_date,date):
        raise ValueError("Dashboard end date must be a valid date.")
    if start_date and end_date and start_date>end_date:
        raise ValueError("Dashboard start date must be on or before the end date.")
    monthly=defaultdict(float)
    if category not in ("All",sales_category,None,""):
        return 0.0,monthly
    state={}
    for row in rows:
        if not row or len(row)<6: continue
        dt,sku,item,movement,qty,unit_cost,*rest=row
        if not isinstance(dt,(date,datetime)) or sku is None or not str(sku).strip():
            continue
        if movement not in ("Purchase","Sale") or isinstance(qty,bool) or not isinstance(qty,(int,float)) or qty<=0:
            continue
        current=dt.date() if isinstance(dt,datetime) else dt
        if current.year>int(year) or (end_date and current>end_date): continue
        if movement=="Purchase" and (isinstance(unit_cost,bool) or not isinstance(unit_cost,(int,float)) or unit_cost<0):
            continue
        sku_state=state.setdefault(str(sku),{"qty":0.0,"value":0.0})
        if movement=="Purchase":
            valued_qty=max(0.0,float(qty)+min(0.0,sku_state["qty"]))
            sku_state["value"]+=valued_qty*float(unit_cost)
            sku_state["qty"]+=float(qty)
        else:
            available=max(0.0,sku_state["qty"])
            sold=min(float(qty),available)
            average=sku_state["value"]/sku_state["qty"] if sku_state["qty"]>0 else 0.0
            cogs=sold*average
            sku_state["qty"]-=float(qty)
            sku_state["value"]=max(0.0,sku_state["value"]-cogs)
            if current.year==int(year) and (start_date is None or current>=start_date) and (end_date is None or current<=end_date):
                monthly[current.month]+=cogs
    return sum(monthly.values()),monthly

def validate_inventory(rows):
    """Return actionable inventory input issues without counting invalid movements."""
    issues=[]; last_date={}; stock=defaultdict(float)
    for index,row in enumerate(rows, start=5):
        if not row or len(row)<6 or not any(v not in (None,"") for v in row[:6]): continue
        dt,sku,item,movement,qty,unit_cost,*rest=row
        sku_text=str(sku).strip() if sku is not None else ""
        if not sku_text:
            issues.append({"row":index,"sku":"","issue":"Missing SKU"}); continue
        sku=str(sku)
        if not isinstance(dt,(date,datetime)):
            issues.append({"row":index,"sku":sku,"issue":"Missing or invalid movement date"}); continue
        current=dt.date() if isinstance(dt,datetime) else dt
        if sku in last_date and current < last_date[sku]:
            issues.append({"row":index,"sku":sku,"issue":"Out-of-order date; sort this SKU's movements oldest to newest"})
        # Keep the latest date already encountered, matching the Excel formula
        # that checks every prior movement for a later date.
        last_date[sku]=max(current,last_date.get(sku,current))
        if movement not in ("Purchase","Sale"):
            issues.append({"row":index,"sku":sku,"issue":"Movement must be Purchase or Sale"}); continue
        if isinstance(qty,bool) or not isinstance(qty,(int,float)) or qty<=0:
            issues.append({"row":index,"sku":sku,"issue":"Quantity must be a positive number"}); continue
        if movement=="Purchase" and (isinstance(unit_cost,bool) or not isinstance(unit_cost,(int,float)) or unit_cost<0):
            issues.append({"row":index,"sku":sku,"issue":"Purchase unit cost must be zero or greater"}); continue
        if movement=="Sale" and qty>stock[sku]:
            issues.append({"row":index,"sku":sku,"issue":f"Overselling: sale quantity {qty:g} exceeds available stock {stock[sku]:g}"})
        stock[sku] += qty if movement=="Purchase" else -qty
    return issues

def value_inventory(rows):
    state={}
    for row in rows:
        if not row or len(row)<6 or not any(v not in (None,"") for v in row[:6]): continue
        dt,sku,item,movement,qty,unit_cost,*rest=row
        if not isinstance(dt,(date,datetime)): continue
        if sku is None or not str(sku).strip(): continue
        if movement not in ("Purchase","Sale"): continue
        if isinstance(qty,bool) or not isinstance(qty,(int,float)) or qty<=0: continue
        if movement=="Purchase" and (isinstance(unit_cost,bool) or not isinstance(unit_cost,(int,float)) or unit_cost<0): continue
        s=state.setdefault(str(sku),{"qty":0.0,"value":0.0,"cogs":0.0})
        if movement=="Purchase":
            # A purchase first clears any prior negative-stock deficit.
            # Only units remaining after that deficit carry inventory value.
            valued_qty=max(0.0, float(qty)+min(0.0,s["qty"]))
            s["value"]+=valued_qty*float(unit_cost); s["qty"]+=float(qty)
        else:
            available=max(0.0,s["qty"]); sold=min(float(qty),available)
            avg=s["value"]/s["qty"] if s["qty"]>0 else 0.0
            cogs=sold*avg; s["qty"]-=float(qty); s["value"]=max(0.0,s["value"]-cogs); s["cogs"]+=cogs
    return state

def validate_transaction_rows(rows):
    issues=[]
    for index,row in enumerate(rows,start=3):
        if not row or not any(v not in (None,"") for v in row[:7]): continue
        dt,kind,category,description,amount,*rest=(list(row)+[None]*7)[:7]
        if not isinstance(dt,(date,datetime)): issues.append({"row":index,"issue":"Missing or invalid date"})
        if kind not in ("Income","Expense"): issues.append({"row":index,"issue":"Type must be Income or Expense"})
        if isinstance(amount,bool) or not isinstance(amount,(int,float)) or amount<=0: issues.append({"row":index,"issue":"Amount must be a positive number"})
    return issues

def _as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def validate_payment_rows(rows, label="invoice"):
    """Validate AR/AP references, dates and payment amounts for populated input rows."""
    issues = []
    for index, row in enumerate(rows, start=3):
        # Balance and Status are formula columns; only the input columns determine
        # whether this is a populated record.
        if not row or not any(v not in (None, "") for v in row[:7]) and not any(
            v not in (None, "") for v in row[9:10]
        ):
            continue

        ref = row[0] if len(row) > 0 else None
        issue_raw = row[2] if len(row) > 2 else None
        due_raw = row[3] if len(row) > 3 else None
        original = row[5] if len(row) > 5 else None
        paid = row[6] if len(row) > 6 else None
        last_payment_raw = row[9] if len(row) > 9 else None

        if ref is None or not str(ref).strip():
            issues.append({"row": index, "issue": f"Missing {label} reference"})

        issue_date = _as_date(issue_raw)
        due_date = _as_date(due_raw)
        last_payment_date = _as_date(last_payment_raw)

        if issue_date is None:
            issues.append({"row": index, "issue": "Missing or invalid issue date"})
        if due_date is None:
            issues.append({"row": index, "issue": "Missing or invalid due date"})
        elif issue_date is not None and due_date < issue_date:
            issues.append({"row": index, "issue": "Due date is before issue date"})

        if isinstance(original, bool) or not isinstance(original, (int, float)) or original <= 0:
            issues.append({"row": index, "issue": "Original amount must be greater than zero"})

        if paid in (None, ""):
            paid = 0
        if isinstance(paid, bool) or not isinstance(paid, (int, float)) or paid < 0:
            issues.append({"row": index, "issue": "Amount paid must be zero or greater"})
        elif isinstance(original, (int, float)) and not isinstance(original, bool) and paid > original:
            issues.append({"row": index, "issue": "Overpayment exceeds the original amount"})

        if isinstance(paid, (int, float)) and not isinstance(paid, bool) and paid > 0:
            if last_payment_date is None:
                issues.append({"row": index, "issue": "Missing or invalid last payment date"})
            elif issue_date is not None and last_payment_date < issue_date:
                issues.append({"row": index, "issue": "Last payment date is before issue date"})
        elif last_payment_raw not in (None, ""):
            if last_payment_date is None:
                issues.append({"row": index, "issue": "Invalid last payment date"})
            elif issue_date is not None and last_payment_date < issue_date:
                issues.append({"row": index, "issue": "Last payment date is before issue date"})

    return issues

def calculate_tax_balance(rows, default_rate):
    """Calculate the tax worksheet balance, resolving its Settings-linked rate."""
    if (
        isinstance(default_rate, bool)
        or not isinstance(default_rate, (int, float))
        or not 0 <= default_rate <= 1
    ):
        default_rate = 0.0

    total = 0.0
    for row in rows:
        if not row or len(row) < 7:
            continue
        base, rate, input_tax, paid = row[1], row[2], row[4], row[6]
        if isinstance(base, bool) or not isinstance(base, (int, float)):
            continue

        if isinstance(rate, (int, float)) and not isinstance(rate, bool):
            effective_rate = float(rate)
        elif isinstance(rate, str) and rate.strip().upper() == "=SETTINGS!$B$5":
            effective_rate = float(default_rate)
        else:
            continue

        if not 0 <= effective_rate <= 1:
            continue
        valid_input_tax = (
            float(input_tax)
            if isinstance(input_tax, (int, float))
            and not isinstance(input_tax, bool)
            and input_tax >= 0
            else 0.0
        )
        valid_paid = (
            float(paid)
            if isinstance(paid, (int, float))
            and not isinstance(paid, bool)
            and paid >= 0
            else 0.0
        )
        total += float(base) * effective_rate - valid_input_tax - valid_paid

    return total


def validate_currency_code(value):
    """Return a normalized three-letter currency code or raise a clear error."""
    code = str(value or "").strip().upper()
    if not re.fullmatch(r"[A-Z]{3}", code):
        raise ValueError("Currency Code must contain exactly three letters, e.g. USD or PKR.")
    return code
