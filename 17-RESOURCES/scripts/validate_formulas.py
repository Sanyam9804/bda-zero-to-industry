"""Recalculates workbook formulas with the `formulas` library and compares key results with
Python-computed expected values (answer_key_data.json).  pip install formulas openpyxl
Usage: python validate_formulas.py
"""
import json, sys, warnings, datetime as dt
from pathlib import Path
import formulas
warnings.filterwarnings("ignore")
ROOT = Path(__file__).resolve().parents[2]
KEY = json.load(open(Path(__file__).parent / "answer_key_data.json"))
results = []

def calc(path):
    xl = formulas.ExcelModel().loads(str(path)).finish()
    sol = xl.calculate()
    book = path.name.upper()
    def get(sheet, cell):
        k = f"'[{path.name}]{sheet.upper()}'!{cell}"
        v = sol.get(k)
        if v is None:
            raise KeyError(k)
        x = v.value[0, 0]
        return x
    return get

def check(name, got, exp, tol=1e-6):
    try:
        ok = abs(float(got) - float(exp)) <= tol * max(1, abs(float(exp)))
    except Exception:
        ok = str(got) == str(exp)
    results.append((name, ok, got, exp))

def run():
    # --- Lead management
    g = calc(ROOT / "13-INDUSTRY-PROJECTS/project-1-lead-management/Lead_Management_System.xlsx")
    k = KEY["lead_mgmt"]
    for cell, key in [("B3","total"),("B4","open"),("B5","won"),("B6","lost"),("B7","conv"),("B8","open_value"),("B9","won_value"),("B10","overdue"),("B11","due_today")]:
        check(f"LeadMgmt Summary!{cell} ({key})", g("Summary", cell), k[key])
    # --- Dashboard
    g = calc(ROOT / "13-INDUSTRY-PROJECTS/project-2-sales-dashboard/Sales_Performance_Dashboard.xlsx")
    k = KEY["dashboard"]
    for cell, key in [("B3","calls"),("B4","connected"),("B6","qualified"),("B7","meetings"),("B8","conversions"),("B9","revenue")]:
        check(f"Dashboard {cell} ({key})", g("Dashboard", cell), k[key])
    for i, b in enumerate(["Neha Rao","Arjun Mehta","Priya Nair","Rohan Das","Sneha Iyer","Karan Singh"], start=15):
        check(f"Dashboard H{i} revenue {b}", g("Dashboard", f"H{i}"), k["per_bda"][b]["Revenue"])
        check(f"Dashboard I{i} target {b}", g("Dashboard", f"I{i}"), k["targets"][b] * 3)
    for i, m in enumerate(["9","10","11"], start=25):
        check(f"Dashboard F{i} month {m} revenue", g("Dashboard", f"F{i}"), k["monthly"][m]["Revenue"])
    # --- Tracker pack
    g = calc(ROOT / "06-EXCEL-FOR-BDA/workbooks/02_BDA_Tracker_Pack.xlsx")
    k = KEY["trackers"]
    check("Pipeline P11 open pipeline", g("Pipeline", "P11"), k["pipeline_open_value"])
    check("Pipeline P12 open weighted", g("Pipeline", "P12"), k["pipeline_weighted"])
    for i, s in enumerate(k["stage_counts"], start=2):
        check(f"Pipeline O{i} count {s}", g("Pipeline", f"O{i}"), k["stage_counts"][s])
    for i, s in enumerate(k["source_leads"], start=2):
        check(f"LeadSource B{i} {s}", g("Lead_Source_Analysis", f"B{i}"), k["source_leads"][s])
        check(f"LeadSource C{i} {s} won", g("Lead_Source_Analysis", f"C{i}"), k["source_won"][s])
    check("Customers Q1 active", g("Customer_Database", "Q1"), k["active_customers"])
    check("Customers Q2 MRR", g("Customer_Database", "Q2"), k["mrr_active"])
    check("FollowUp J1 overdue", g("Follow_up_Tracker", "J1"), k["followup_overdue"])
    check("FollowUp J2 due today", g("Follow_up_Tracker", "J2"), k["followup_today"])
    # --- Practice workbook: evaluate each answer formula by dropping it into a temp copy
    import openpyxl, tempfile, shutil
    src = ROOT / "06-EXCEL-FOR-BDA/workbooks/01_Excel_Practice.xlsx"
    wb = openpyxl.load_workbook(src)
    ws = wb["Exercises"]
    for item in KEY["practice"]:
        ws.cell(row=item["no"] + 1, column=6, value=item["formula"])
    tmpd = Path(tempfile.mkdtemp()); tmp = tmpd / "practice_check.xlsx"; wb.save(tmp)
    g = calc(tmp)
    for item in KEY["practice"]:
        try:
            got = g("Exercises", f"F{item['no']+1}")
        except Exception as e:
            results.append((f"Practice #{item['no']} {item['skill']}", False, f"ERR {e}", item["answer"])); continue
        exp = item["answer"]
        if isinstance(exp, str) and len(exp) == 10 and exp[4] == "-":  # a date
            y, m, d = map(int, exp.split("-")); exp = (dt.date(y, m, d) - dt.date(1899, 12, 30)).days
        if item['skill'] == 'TRIM':  # the `formulas` library does not collapse inner spaces; real Excel TRIM does
            got = ' '.join(str(got).split())
        check(f"Practice #{item['no']} {item['skill']}", got, exp)
    shutil.rmtree(tmpd, ignore_errors=True)

run()
bad = [r for r in results if not r[1]]
for name, ok, got, exp in results:
    print(("PASS " if ok else "FAIL ") + f"{name}: got={got!r} expected={exp!r}")
print(f"\n{len(results)-len(bad)}/{len(results)} checks passed")
sys.exit(1 if bad else 0)
