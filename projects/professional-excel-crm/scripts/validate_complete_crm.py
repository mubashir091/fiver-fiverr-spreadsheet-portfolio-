"""Structural, formula, edge-case and LibreOffice checks for the integrated CRM."""
from pathlib import Path
from datetime import date, datetime, timedelta
import shutil
import subprocess
import tempfile
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parents[1]
FILE=ROOT/"output"/"Professional_Small_Business_CRM.xlsx"
EXPECTED=["Dashboard","Leads","Customers","Contacts","Deals & Pipeline","Activities","Follow-ups & Tasks","Reports","Sales Targets","Import & Validation","Settings","Instructions"]
CAP={"Leads":300,"Customers":300,"Contacts":500,"Deals & Pipeline":500,"Activities":1000,"Follow-ups & Tasks":500,"Sales Targets":100}
ERRORS={"#REF!","#DIV/0!","#VALUE!","#NAME?","#N/A","#NUM!","#NULL!"}

def date_only(value):
    return value.date() if isinstance(value, datetime) else value

def recalc_with_libreoffice(source, output_dir):
    exe=shutil.which("libreoffice") or shutil.which("soffice")
    assert exe, "LibreOffice is required for integrated workbook recalculation"
    profile=Path(output_dir)/"lo-profile"
    cmd=[exe,"--headless",f"-env:UserInstallation={profile.as_uri()}","--convert-to","xlsx","--outdir",str(output_dir),str(source)]
    result=subprocess.run(cmd,capture_output=True,text=True,timeout=120)
    target=Path(output_dir)/source.name
    assert target.exists(), f"LibreOffice did not create recalculated workbook: {result.stdout} {result.stderr}"
    return target

def check_no_formula_errors(path):
    wb=load_workbook(path,data_only=True)
    found=[]
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type=="e" or (isinstance(cell.value,str) and cell.value in ERRORS):
                    found.append(f"{ws.title}!{cell.coordinate}={cell.value}")
    wb.close()
    assert not found, "Formula errors after LibreOffice recalculation: "+", ".join(found[:25])


def has_list_validation(ws, cell_range, defined_name):
    return any(
        dv.type == "list"
        and str(dv.sqref) == cell_range
        and (dv.formula1 or "").lstrip("=") == defined_name
        for dv in ws.data_validations.dataValidation
    )

def main():
    assert FILE.exists() and FILE.stat().st_size>25000, "CRM workbook missing or unexpectedly small"
    wb=load_workbook(FILE,data_only=False)
    assert wb.sheetnames==EXPECTED, wb.sheetnames
    for name,cap in CAP.items():
        ws=wb[name]
        assert len(ws.tables)==1, f"{name}: missing table"
        t=next(iter(ws.tables.values()))
        assert t.ref.endswith(str(5+cap)), f"{name}: wrong table capacity {t.ref}"
        ids=[ws.cell(r,1).value for r in range(6,6+cap)]
        assert len(ids)==cap and len(set(ids))==cap and all(ids), f"{name}: ID sequence invalid"
        assert any("COUNTIF" in (dv.formula1 or "") for dv in ws.data_validations.dataValidation), f"{name}: ID uniqueness validation missing"
        assert len(ws.conditional_formatting)>=1, f"{name}: duplicate-ID warning formatting missing"
    assert len(wb["Dashboard"]._charts)==2
    assert len(wb["Dashboard"].data_validations.dataValidation) >= 4
    dashboard = wb["Dashboard"]
    filter_validations = {str(dv.sqref): dv.formula1 for dv in dashboard.data_validations.dataValidation}
    expected_dashboard_filters = {
        "=lstDashboardOwner": ("lstDashboardOwner", "AA6"),
        "=lstDashboardLeadSource": ("lstDashboardLeadSource", "AB6"),
        "=lstDashboardDealStage": ("lstDashboardDealStage", "AC6"),
    }
    for formula, (defined_name, first_cell) in expected_dashboard_filters.items():
        assert formula in filter_validations.values(), f"Dashboard filter must use {defined_name}"
        assert defined_name in wb.defined_names, f"Missing dashboard filter list {defined_name}"
        assert wb["Settings"][first_cell].value == "All", (
            f"{defined_name} must start with the All reset option"
        )
    pipeline_chart, status_chart = dashboard._charts
    assert pipeline_chart.ser[0].cat.strRef.f == "'Dashboard'!$N$2:$N$21"
    assert status_chart.ser[0].cat.strRef.f == "'Dashboard'!$R$2:$R$21"
    assert pipeline_chart.width >= 12 and status_chart.width >= 12
    assert pipeline_chart.x_axis.title.tx.rich.p[0].r[0].t == "Deal stage"
    assert pipeline_chart.y_axis.title.tx.rich.p[0].r[0].t == "Open deal value"
    assert has_list_validation(wb["Sales Targets"], "C6:C105", "lstTargetOwner")
    assert wb["Settings"]["E6"].value.startswith("=IF(G6")
    assert len(wb["Leads"].data_validations.dataValidation)>=3
    assert len(wb["Follow-ups & Tasks"].data_validations.dataValidation)>=4
    assert len(wb["Contacts"].data_validations.dataValidation)>=2

    # Group 1: core record relationships must be connected by the correct ID lists.
    expected_relationships = {
        "Leads": {"R6:R305": "lstCustomerIDs"},
        "Customers": {"C6:C305": "lstLeadIDs"},
        "Contacts": {"B6:B505": "lstCustomerIDs"},
        "Deals & Pipeline": {
            "D6:D505": "lstLeadIDs",
            "E6:E505": "lstCustomerIDs",
        },
    }
    for sheet_name, expected in expected_relationships.items():
        for cell_range, defined_name in expected.items():
            assert has_list_validation(wb[sheet_name], cell_range, defined_name), (
                f"{sheet_name} {cell_range}: missing relationship dropdown {defined_name}"
            )

    # Check that sample links resolve in both directions where applicable.
    assert wb["Leads"]["R8"].value == "CUST-0001"
    assert wb["Customers"]["C6"].value == "LEAD-0003"
    assert wb["Contacts"]["B6"].value in {
        wb["Customers"].cell(r, 1).value for r in range(6, 6 + CAP["Customers"])
    }
    lead_ids = {wb["Leads"].cell(r, 1).value for r in range(6, 6 + CAP["Leads"])}
    customer_ids = {wb["Customers"].cell(r, 1).value for r in range(6, 6 + CAP["Customers"])}
    for r in range(6, 9):
        lead_id = wb["Deals & Pipeline"].cell(r, 4).value
        customer_id = wb["Deals & Pipeline"].cell(r, 5).value
        assert not lead_id or lead_id in lead_ids, f"Deals & Pipeline!D{r}: invalid Lead ID"
        assert not customer_id or customer_id in customer_ids, f"Deals & Pipeline!E{r}: invalid Customer ID"

    # Core deal calculations must remain formula-driven and reference Settings.
    for r in range(6, 9):
        assert "Settings!$A$40:$B$59" in wb["Deals & Pipeline"].cell(r, 9).value
        assert f"J{r}*I{r}" in wb["Deals & Pipeline"].cell(r, 11).value
    assert "SUMPRODUCT(MAX(" in wb["Leads"]["P6"].value
    assert "SUMPRODUCT(MIN(IF(" in wb["Leads"]["Q6"].value
    assert "SUMPRODUCT(MAX(" in wb["Customers"]["O6"].value
    assert "SUMPRODUCT(MIN(IF(" in wb["Customers"]["P6"].value
    assert wb["Sales Targets"]["O6"].value.startswith("=IF(B6=")
    assert wb["Sales Targets"]["O7"].value.startswith("=IF(B7=")
    assert wb["Reports"]["B15"].value=="=IFERROR(B13/(B13+B14),0)"
    assert wb["Sales Targets"]["B6"].value=="Q4 2026 Revenue Target"
    assert "IF(D6" in wb["Sales Targets"]["J6"].value
    assert "IF(D6" in wb["Sales Targets"]["K6"].value
    assert "<>Completed" in wb["Leads"]["Q6"].value and "<>Cancelled" in wb["Leads"]["Q6"].value
    assert wb["Follow-ups & Tasks"]["A9"].value=="TASK-0004"
    for ws in wb.worksheets:
        assert ws.sheet_view.showGridLines is False
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value,str) and cell.value.startswith("="):
                    assert not cell.value.startswith("= ="), f"{ws.title}!{cell.coordinate}: malformed formula"
    wb.close()

    with tempfile.TemporaryDirectory(prefix="crm-lo-") as temp:
        temp=Path(temp)
        recalculated=recalc_with_libreoffice(FILE,temp)
        check_no_formula_errors(recalculated)
        values=load_workbook(recalculated,data_only=True)
        dash=values["Dashboard"]
        for cell,expected in {"A8":4,"D8":1,"G8":2,"J8":2}.items():
            assert dash[cell].value==expected, f"Dashboard {cell}: {dash[cell].value}"
        for cell,expected in {"A12":44900,"D12":27075,"G12":9200,"J12":3}.items():
            assert abs(dash[cell].value-expected)<0.01, f"Dashboard {cell}: {dash[cell].value}"
        # Group 1 sample values: latest completed contact, earliest open follow-up,
        # stage probabilities and weighted pipeline values.
        expected_dates = {
            ("Leads", "P6"): date(2026, 12, 15),
            ("Leads", "Q6"): date(2026, 12, 20),
            ("Customers", "O6"): date(2026, 12, 14),
            ("Customers", "P6"): date(2026, 12, 28),
        }
        for (sheet_name, cell_ref), expected_date in expected_dates.items():
            actual = date_only(values[sheet_name][cell_ref].value)
            assert actual == expected_date, f"{sheet_name}!{cell_ref}: {actual} != {expected_date}"

        deals = values["Deals & Pipeline"]
        for cell_ref, expected in {"I6": 0.5, "I7": 1.0, "I8": 0.75}.items():
            assert abs(deals[cell_ref].value - expected) < 0.0001, (
                f"Deals & Pipeline!{cell_ref}: probability {deals[cell_ref].value}"
            )
        for cell_ref, expected in {"K6": 13200, "K8": 13875}.items():
            assert abs(deals[cell_ref].value - expected) < 0.01, (
                f"Deals & Pipeline!{cell_ref}: weighted value {deals[cell_ref].value}"
            )
        assert deals["K7"].value in (None, ""), "Closed Won deal must not remain in weighted pipeline"

        targets=values["Sales Targets"]
        assert abs(targets["J6"].value-9200)<0.01
        assert targets["K6"].value==1
        assert abs(targets["L6"].value-(9200/60000))<0.0001
        assert abs(targets["M6"].value-50800)<0.01
        assert targets["N6"].value==2
        assert targets["O7"].value in (None,""), f"Unused target row: {targets['O7'].value}"
        values.close()

        edge=temp/"CRM_Edge_Cases.xlsx"
        test_wb=load_workbook(FILE)
        act=test_wb["Activities"]
        act["E9"]="Completed activity without a date"
        act["G9"]="Completed"
        act["J9"]="LEAD-0004"
        task=test_wb["Follow-ups & Tasks"]
        task["B11"]="Earlier lead follow-up"
        task["E11"]="To Do"
        task["H11"]=date(2026,12,19)
        task["K11"]="LEAD-0001"
        task["J11"]="Alex Morgan"
        task["B12"]="Deferred task"
        task["E12"]="Deferred"
        test_wb["Settings"]["U11"]="Deferred"
        task["H12"]=date(2026,12,18)
        task["K12"]="LEAD-0001"
        task["J12"]="Mina Shah"
        task["B14"]="Blank status task"
        task["H14"]=date(2026,12,17)
        task["K14"]="LEAD-0001"
        task["J14"]="Alex Morgan"
        task["E13"]="Completed"
        leads=test_wb["Leads"]
        leads["B10"]=date(2026,12,20)
        leads["G10"]="email-only@example.com"
        leads["J10"]="Website"
        leads["K10"]="Alex Morgan"
        leads["L10"]="New"
        deals=test_wb["Deals & Pipeline"]
        deals["B9"]="Unstaged test deal"
        deals["F9"]=date(2026,12,20)
        deals["G9"]="Alex Morgan"
        deals["J9"]=5000
        test_wb.save(edge)
        test_wb.close()
        edge_dir=temp/"edge-recalc"
        edge_dir.mkdir()
        edge_recalc=recalc_with_libreoffice(edge,edge_dir)
        check_no_formula_errors(edge_recalc)
        edge_values=load_workbook(edge_recalc,data_only=True)
        assert edge_values["Leads"]["P9"].value in (None,""), "Undated completed activity must not become 0-Jan-1900"
        assert date_only(edge_values["Leads"]["Q6"].value)==date(2026,12,18), f"Earliest follow-up not selected: {edge_values['Leads']['Q6'].value}"
        assert edge_values["Dashboard"]["A8"].value==5
        assert edge_values["Dashboard"]["J8"].value==2
        assert abs(edge_values["Dashboard"]["A12"].value-44900)<0.01
        assert abs(edge_values["Dashboard"]["D12"].value-27075)<0.01
        assert edge_values["Reports"]["B5"].value==5
        assert edge_values["Reports"]["B20"].value==5
        # Two additional dated, nonblank open tasks (To Do and Deferred) are overdue.
        # The blank-status task is intentionally excluded, so both all-owner totals rise by two.
        assert edge_values["Reports"]["B21"].value==5, "Reports must count both added overdue open tasks"
        assert edge_values["Dashboard"]["J12"].value==5, "Dashboard must count both added overdue open tasks"
        assert abs(edge_values["Reports"]["B22"].value-(1/7))<0.0001
        edge_values.close()

        custom_file=temp/"CRM_Custom_Stage.xlsx"
        custom_wb=load_workbook(FILE)
        custom_wb["Settings"]["O12"]="Pilot"
        custom_wb["Settings"]["A46"]="Pilot"
        custom_wb["Settings"]["B46"]=0.6
        custom_deal=custom_wb["Deals & Pipeline"]
        custom_deal["B9"]="Pilot stage test"
        custom_deal["F9"]=date(2026,12,20)
        custom_deal["G9"]="Alex Morgan"
        custom_deal["H9"]="Pilot"
        custom_deal["J9"]=5000
        custom_wb.save(custom_file)
        custom_wb.close()
        custom_dir=temp/"custom-recalc"
        custom_dir.mkdir()
        custom_recalc=recalc_with_libreoffice(custom_file,custom_dir)
        check_no_formula_errors(custom_recalc)
        custom_values=load_workbook(custom_recalc,data_only=True)
        assert custom_values["Dashboard"]["J8"].value==3
        assert abs(custom_values["Dashboard"]["A12"].value-49900)<0.01
        assert abs(custom_values["Dashboard"]["D12"].value-30075)<0.01
        assert custom_values["Dashboard"]["N8"].value=="Pilot"
        assert custom_values["Dashboard"]["O8"].value==1
        assert abs(custom_values["Dashboard"]["P8"].value-5000)<0.01
        custom_values.close()

        # Dashboard data-quality regression: empty Active row, Closed Won without
        # Actual Close Date, and a pasted/unconfigured stage must not inflate KPIs.
        quality_file=temp/"CRM_Dashboard_Data_Quality.xlsx"
        quality_wb=load_workbook(FILE)
        quality_wb["Customers"]["M8"]="Active"
        quality_wb["Customers"]["N8"]="Alex Morgan"
        quality_deals=quality_wb["Deals & Pipeline"]
        quality_deals["B9"]="Won deal without close date"
        quality_deals["F9"]=date(2026,12,20)
        quality_deals["G9"]="Alex Morgan"
        quality_deals["H9"]="Closed Won"
        quality_deals["J9"]=3000
        quality_deals["M9"]=None
        quality_deals["B10"]="Unknown pasted stage"
        quality_deals["F10"]=date(2026,12,20)
        quality_deals["G10"]="Alex Morgan"
        quality_deals["H10"]="Bogus"
        quality_deals["J10"]=5000
        quality_wb.save(quality_file)
        quality_wb.close()
        quality_dir=temp/"quality-recalc"
        quality_dir.mkdir()
        quality_recalc=recalc_with_libreoffice(quality_file,quality_dir)
        check_no_formula_errors(quality_recalc)
        quality_values=load_workbook(quality_recalc,data_only=True)
        assert quality_values["Dashboard"]["G8"].value==2, "Empty Active customer row must not count"
        assert quality_values["Dashboard"]["J8"].value==2, "Unconfigured stage must not count as an open deal"
        assert abs(quality_values["Dashboard"]["A12"].value-44900)<0.01, "Unconfigured stage must not inflate pipeline"
        assert abs(quality_values["Dashboard"]["D12"].value-27075)<0.01, "Unconfigured stage must not inflate weighted forecast"
        assert abs(quality_values["Dashboard"]["G12"].value-9200)<0.01, "Closed Won without Actual Close Date must not count"
        quality_values.close()

        period_file=temp/"CRM_Period_Filter.xlsx"
        period_wb=load_workbook(FILE)
        period_wb["Dashboard"]["A5"]="This Month"
        # Keep this period-filter test valid in any month: place the three sample
        # leads inside the current month and the added won deal in the prior month.
        current_month_start=date.today().replace(day=1)
        period_leads=period_wb["Leads"]
        for row_index in range(6,9):
            period_leads.cell(row_index,2).value=current_month_start
        prior_month_end=current_month_start-timedelta(days=1)
        period_deal=period_wb["Deals & Pipeline"]
        for row_index in range(6,9):
            if period_deal.cell(row_index,8).value=="Closed Won" and period_deal.cell(row_index,13).value is not None:
                period_deal.cell(row_index,13).value=current_month_start
        period_deal["B9"]="Prior-period won deal"
        period_deal["F9"]=prior_month_end-timedelta(days=15)
        period_deal["G9"]="Alex Morgan"
        period_deal["H9"]="Closed Won"
        period_deal["J9"]=1000
        period_deal["M9"]=prior_month_end-timedelta(days=5)
        period_wb.save(period_file)
        period_wb.close()
        period_dir=temp/"period-recalc"
        period_dir.mkdir()
        period_recalc=recalc_with_libreoffice(period_file,period_dir)
        check_no_formula_errors(period_recalc)
        period_values=load_workbook(period_recalc,data_only=True)
        assert period_values["Dashboard"]["A8"].value==3
        assert period_values["Dashboard"]["D8"].value==1
        assert period_values["Dashboard"]["G8"].value==2
        assert period_values["Dashboard"]["J8"].value==2
        assert abs(period_values["Dashboard"]["A12"].value-44900)<0.01
        assert abs(period_values["Dashboard"]["D12"].value-27075)<0.01
        assert abs(period_values["Dashboard"]["G12"].value-9200)<0.01
        period_values.close()

        target_file=temp/"CRM_Target_Scopes.xlsx"
        target_wb=load_workbook(FILE)
        target_month_start=date.today().replace(day=1)
        next_month_start=(target_month_start.replace(day=28)+timedelta(days=4)).replace(day=1)
        target_month_end=next_month_start-timedelta(days=1)
        target_deals=target_wb["Deals & Pipeline"]
        target_deals["M7"]=target_month_start
        target_deals["B9"]="Alex won deal"
        target_deals["F9"]=target_month_start
        target_deals["G9"]="Alex Morgan"
        target_deals["H9"]="Closed Won"
        target_deals["J9"]=5000
        target_deals["M9"]=target_month_start
        target_sheet=target_wb["Sales Targets"]
        target_sheet["B7"]="Alex Individual Target"
        target_sheet["C7"]="Alex Morgan"
        target_sheet["D7"]="Individual"
        target_sheet["F7"]=target_month_start
        target_sheet["G7"]=target_month_end
        target_sheet["H7"]=5000
        target_sheet["I7"]=2
        target_sheet["B8"]="Team Target"
        target_sheet["C8"]="Team"
        target_sheet["D8"]="Team"
        target_sheet["F8"]=target_month_start
        target_sheet["G8"]=target_month_end
        target_sheet["H8"]=15000
        target_sheet["I8"]=3
        target_wb.save(target_file)
        target_wb.close()
        target_dir=temp/"target-recalc"
        target_dir.mkdir()
        target_recalc=recalc_with_libreoffice(target_file,target_dir)
        check_no_formula_errors(target_recalc)
        target_values=load_workbook(target_recalc,data_only=True)
        assert abs(target_values["Sales Targets"]["J7"].value-5000)<0.01
        assert target_values["Sales Targets"]["K7"].value==1
        assert abs(target_values["Sales Targets"]["L7"].value-1.0)<0.0001
        assert target_values["Sales Targets"]["M7"].value==0
        assert target_values["Sales Targets"]["N7"].value==1
        assert target_values["Sales Targets"]["O7"].value=="In Progress"
        assert abs(target_values["Sales Targets"]["J8"].value-14200)<0.01
        assert target_values["Sales Targets"]["K8"].value==2
        target_values.close()
    print("PASS: 12 sheets, shared templates, dynamic Dashboard, KPI definitions, custom stages/statuses, owner-scoped targets, zero formula errors and edge cases.")

if __name__=="__main__":
    main()
