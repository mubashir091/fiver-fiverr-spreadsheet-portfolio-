from collections import defaultdict
from datetime import date, datetime
import re

def summarize_transactions(rows, year, start_date=None, end_date=None, category="All"):
    if isinstance(start_date, datetime): start_date = start_date.date()
    if isinstance(end_date, datetime): end_date = end_date.date()
    totals={"income":0.0,"expenses":0.0}; monthly=defaultdict(lambda:[0.0,0.0])
    for row in rows:
        dt,kind,cat,description,amount,*rest=row
        if not isinstance(dt,(date,datetime)) or not isinstance(amount,(int,float)) or dt.year!=int(year): continue
        current=dt.date() if isinstance(dt,datetime) else dt
        if start_date and current<start_date: continue
        if end_date and current>end_date: continue
        if category not in ("All",None,"") and cat!=category: continue
        if kind=="Income": totals["income"]+=float(amount); monthly[dt.month][0]+=float(amount)
        elif kind=="Expense": totals["expenses"]+=float(amount); monthly[dt.month][1]+=float(amount)
    return totals,monthly

def value_inventory(rows):
    state={}
    for row in rows:
        dt,sku,item,movement,qty,unit_cost,*rest=row
        if not sku or not isinstance(qty,(int,float)) or qty<=0: continue
        s=state.setdefault(str(sku),{"qty":0.0,"value":0.0,"cogs":0.0})
        if movement=="Purchase": s["value"]+=float(qty)*float(unit_cost or 0); s["qty"]+=float(qty)
        elif movement=="Sale":
            sold=min(float(qty),s["qty"]); avg=s["value"]/s["qty"] if s["qty"] else 0.0
            cogs=sold*avg; s["qty"]-=sold; s["value"]-=cogs; s["cogs"]+=cogs
    return state


def validate_currency_code(value):
    """Return a normalized three-letter currency code or raise a clear error."""
    code = str(value or "").strip().upper()
    if not re.fullmatch(r"[A-Z]{3}", code):
        raise ValueError("Currency Code must contain exactly three letters, e.g. USD or PKR.")
    return code
