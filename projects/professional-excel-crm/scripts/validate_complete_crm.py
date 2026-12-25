"""Structural, formula, edge-case and LibreOffice checks for the integrated CRM."""
from pathlib import Path
from datetime import date, datetime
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
    assert len(wb["Leads"].data_validations.dataValidation)>=3
    assert len(wb["Follow-ups & Tasks"].data_validations.dataValidation)>=4
    assert len(wb["Contacts"].data_validations.dataValidation)>=2
    assert "SUMPRODUCT(MAX(" in wb["Leads"]["P6"].value
    assert "SUMPRODUCT(MIN(IF(" in wb["Leads"]["Q6"].value
    assert "SUMPRODUCT(MAX(" in wb["Customers"]["O6"].value
    assert "SUMPRODUCT(MIN(IF(" in wb["Customers"]["P6"].value
    assert wb["Sales Targets"]["O6"].value.startswith("=IF(B6=")
    assert wb["Sales Targets"]["O7"].value.startswith("=IF(B7=")
    assert wb["Reports"]["B15"].value=="=IFERROR(B13/(B13+B14),0)"
    assert wb["Sales Targets"]["B6"].value=="Q4 2026 Revenue Target"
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
        for cell,expected in {"A5":4,"D5":1,"G5":2,"J5":2}.items():
            assert dash[cell].value==expected, f"Dashboard {cell}: {dash[cell].value}"
        for cell,expected in {"A9":44900,"D9":27075,"G9":9200}.items():
            assert abs(dash[cell].value-expected)<0.01, f"Dashboard {cell}: {dash[cell].value}"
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
        test_wb.save(edge)
        test_wb.close()
        edge_dir=temp/"edge-recalc"
        edge_dir.mkdir()
        edge_recalc=recalc_with_libreoffice(edge,edge_dir)
        check_no_formula_errors(edge_recalc)
        edge_values=load_workbook(edge_recalc,data_only=True)
        assert edge_values["Leads"]["P9"].value in (None,""), "Undated completed activity must not become 0-Jan-1900"
        assert date_only(edge_values["Leads"]["Q6"].value)==date(2026,12,19), f"Earliest follow-up not selected: {edge_values['Leads']['Q6'].value}"
        edge_values.close()
    print("PASS: 12 sheets, 7 registers, fixed-ID safeguards, KPI/target checks, zero LibreOffice errors and edge cases.")

if __name__=="__main__":
    main()
