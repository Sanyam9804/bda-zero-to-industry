"""Builds every Excel workbook and CSV dataset in the academy, plus answer-key data.
Run:  python 17-RESOURCES/scripts/build_all.py     (needs: pip install openpyxl)
"""
import csv, json, sys, datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
sys.path.insert(0, str(Path(__file__).parent))
import datagen as D

ROOT = Path(__file__).resolve().parents[2]
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(bold=True, color="FFFFFF")
KPI_FILL = PatternFill("solid", fgColor="DDEBF7")
DATE_FMT = "dd-mmm-yyyy"
INR = '#,##0'
KEY = {}  # answer-key values shared with validate_formulas.py

def out(path):
    p = ROOT / path
    p.parent.mkdir(parents=True, exist_ok=True)
    return p

def header(ws, row, headers, widths=None):
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill, cell.font = HDR_FILL, HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for c in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(c)].width = (widths[c - 1] if widths else 16)

def put_rows(ws, rows, headers, start=2, datecols=(), moneycols=()):
    for r, row in enumerate(rows, start=start):
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=r, column=c, value=row.get(h))
            if h in datecols:
                cell.number_format = DATE_FMT
            if h in moneycols:
                cell.number_format = INR

def write_csv(path, rows, headers):
    with open(out(path), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(headers)
        for row in rows:
            w.writerow([("" if row.get(h) is None else (row[h].isoformat() if isinstance(row.get(h), dt.date) else row[h])) for h in headers])

LEAD_H = ["Lead ID","Lead Name","Company","Designation","City","Industry","Phone","Email","Source","Status","Priority","Last Contact","Next Follow-up","Expected Value"]
LEAD_W = [9,20,24,18,13,15,13,40,11,14,10,13,14,14]

# ------------------------------------------------------------------ 1. Practice workbook
def build_practice():
    leads = D.leads(200)
    messy = D.messy()
    wb = Workbook()
    ws = wb.active; ws.title = "README"
    for i, line in enumerate([
        "Excel Practice Workbook – BDA Zero-to-Industry (Level 6)",
        "All data is fictional. Phones use 90000xxxxx; emails use example.com.",
        "Sheets: Sales_Data (200 leads), Messy_Data (cleaning practice), Exercises (type your formulas in column E).",
        "Use the fixed 'as-of' date 01-Dec-2026 (not TODAY) so your answers match the answer key.",
        "Answer key: 06-EXCEL-FOR-BDA/answer-keys/excel-practice-answers.md  (attempt first!)",
    ], start=1):
        ws.cell(row=i, column=1, value=line)
    ws["A1"].font = Font(bold=True, size=14); ws.column_dimensions["A"].width = 110
    ws2 = wb.create_sheet("Sales_Data")
    header(ws2, 1, LEAD_H, LEAD_W)
    put_rows(ws2, leads, LEAD_H, datecols=("Last Contact","Next Follow-up"), moneycols=("Expected Value",))
    ws2.freeze_panes = "C2"; ws2.auto_filter.ref = f"A1:N{len(leads)+1}"
    ws3 = wb.create_sheet("Messy_Data")
    mh = ["Raw Name","Company","City, State","Phone (raw)","Email"]
    header(ws3, 1, mh, [24,24,24,18,44])
    put_rows(ws3, messy, mh)
    ws3["G1"] = "Cleaning tasks: (1) TRIM+PROPER names in a new column; (2) remove duplicate rows (Data > Remove Duplicates); (3) split 'City, State' with Text to Columns; (4) make a clean 10-digit phone; (5) lower-case emails."
    ws3.column_dimensions["G"].width = 80
    # Exercises with Python-computed answers
    N = len(leads); L = lambda k: [x[k] for x in leads]
    def cnt(**kw): return sum(all(x[k] == v for k, v in kw.items()) for x in leads)
    def sm(col, **kw): return sum(x[col] for x in leads if all(x[k] == v for k, v in kw.items()))
    vals = L("Expected Value")
    byid = {x["Lead ID"]: x for x in leads}
    asof = D.ASOF
    ex = []
    def add(skill, task, formula, answer): ex.append((skill, task, formula, answer))
    add("COUNTA","Count total leads (Lead ID column).","=COUNTA(Sales_Data!A2:A201)",N)
    add("SUM","Total expected value of all leads.","=SUM(Sales_Data!N2:N201)",sum(vals))
    add("AVERAGE","Average expected value (round to nearest rupee with ROUND).","=ROUND(AVERAGE(Sales_Data!N2:N201),0)",round(sum(vals)/N))
    add("MAX","Highest expected value.","=MAX(Sales_Data!N2:N201)",max(vals))
    add("MIN","Lowest expected value.","=MIN(Sales_Data!N2:N201)",min(vals))
    add("COUNT","How many leads have a Last Contact date? (COUNT counts numbers/dates)","=COUNT(Sales_Data!L2:L201)",sum(1 for x in leads if x["Last Contact"]))
    add("COUNTIF","How many leads have Status = Won?","=COUNTIF(Sales_Data!J2:J201,\"Won\")",cnt(Status="Won"))
    add("COUNTIFS","Won leads from Mumbai.","=COUNTIFS(Sales_Data!J2:J201,\"Won\",Sales_Data!E2:E201,\"Mumbai\")",cnt(Status="Won",City="Mumbai"))
    add("SUMIF","Total expected value from Source = Referral.","=SUMIF(Sales_Data!I2:I201,\"Referral\",Sales_Data!N2:N201)",sm("Expected Value",Source="Referral"))
    add("SUMIFS","Expected value of High priority leads in Status = Qualified.","=SUMIFS(Sales_Data!N2:N201,Sales_Data!K2:K201,\"High\",Sales_Data!J2:J201,\"Qualified\")",sm("Expected Value",Priority="High",Status="Qualified"))
    add("IF","Lead L001: show 'Big' if expected value >= 100000 else 'Small'.","=IF(Sales_Data!N2>=100000,\"Big\",\"Small\")","Big" if byid["L001"]["Expected Value"]>=100000 else "Small")
    v1 = byid["L001"]["Expected Value"]
    add("IFS","Lead L001 tier: >=150000 'A'; >=70000 'B'; otherwise 'C'.","=IFS(Sales_Data!N2>=150000,\"A\",Sales_Data!N2>=70000,\"B\",TRUE,\"C\")","A" if v1>=150000 else ("B" if v1>=70000 else "C"))
    add("AND","Lead L001: 'Call now' if Priority=High AND Status=Qualified else 'Wait'.","=IF(AND(Sales_Data!K2=\"High\",Sales_Data!J2=\"Qualified\"),\"Call now\",\"Wait\")","Call now" if (byid["L001"]["Priority"]=="High" and byid["L001"]["Status"]=="Qualified") else "Wait")
    add("OR","Lead L001: 'Hot source' if Source is Referral OR Website else 'Other'.","=IF(OR(Sales_Data!I2=\"Referral\",Sales_Data!I2=\"Website\"),\"Hot source\",\"Other\")","Hot source" if byid["L001"]["Source"] in ("Referral","Website") else "Other")
    add("IFERROR","Days since last contact for L001 as of 01-Dec-2026; show 'Not contacted' if blank.","=IFERROR(DATE(2026,12,1)-Sales_Data!L2,\"Not contacted\")",(asof-byid["L001"]["Last Contact"]).days if byid["L001"]["Last Contact"] else "Not contacted")
    add("VLOOKUP","Company name for Lead ID L050.","=VLOOKUP(\"L050\",Sales_Data!A2:N201,3,FALSE)",byid["L050"]["Company"])
    add("XLOOKUP","Status of Lead ID L120.","=XLOOKUP(\"L120\",Sales_Data!A2:A201,Sales_Data!J2:J201)",byid["L120"]["Status"])
    add("INDEX+MATCH","Expected value of Lead ID L075.","=INDEX(Sales_Data!N2:N201,MATCH(\"L075\",Sales_Data!A2:A201,0))",byid["L075"]["Expected Value"])
    add("LEFT","First 5 digits of the phone number of L001.","=LEFT(Sales_Data!G2,5)",byid["L001"]["Phone"][:5])
    add("RIGHT","Last 4 digits of the phone number of L001.","=RIGHT(Sales_Data!G2,4)",byid["L001"]["Phone"][-4:])
    add("MID","Characters 6-8 of phone of L001.","=MID(Sales_Data!G2,6,3)",byid["L001"]["Phone"][5:8])
    add("LEN","Length of the email address of L001.","=LEN(Sales_Data!H2)",len(byid["L001"]["Email"]))
    add("TRIM","TRIM the text '  Neha   Rao  '.","=TRIM(\"  Neha   Rao  \")","Neha Rao")
    add("CONCAT","Join name and company of L001 as 'Name - Company'.","=CONCAT(Sales_Data!B2,\" - \",Sales_Data!C2)",f"{byid['L001']['Lead Name']} - {byid['L001']['Company']}")
    add("TEXTJOIN","Join the cities of the first 4 leads with ', '.","=TEXTJOIN(\", \",TRUE,Sales_Data!E2:E5)",", ".join(x["City"] for x in leads[:4]))
    add("FIND","Position of '@' in the email of L001.","=FIND(\"@\",Sales_Data!H2)",byid["L001"]["Email"].index("@")+1)
    add("SEARCH","Position of 'example' (case-insensitive) in the email of L001.","=SEARCH(\"EXAMPLE\",Sales_Data!H2)",byid["L001"]["Email"].lower().index("example")+1)
    add("MID+FIND","Extract the domain (text after @) of L001's email.","=MID(Sales_Data!H2,FIND(\"@\",Sales_Data!H2)+1,100)",byid["L001"]["Email"].split("@")[1])
    add("DATE","Create the date 15-Dec-2026 and subtract 01-Dec-2026 (number of days).","=DATE(2026,12,15)-DATE(2026,12,1)",14)
    add("EOMONTH","End of the month of 01-Dec-2026 (format as date).","=EOMONTH(DATE(2026,12,1),0)",dt.date(2026,12,31))
    add("DATEDIF","Complete months between 15-Jan-2026 and 01-Dec-2026.","=DATEDIF(DATE(2026,1,15),DATE(2026,12,1),\"m\")",10)
    add("ROUND","Round 1/7 of L001's expected value to 0 decimals.","=ROUND(Sales_Data!N2/7,0)",round(v1/7))
    add("ROUNDUP","Round that 1/7 value up to the nearest hundred.","=ROUNDUP(Sales_Data!N2/7,-2)",-(-(v1/7)//100)*100)
    add("ROUNDDOWN","Round that 1/7 value down to the nearest hundred.","=ROUNDDOWN(Sales_Data!N2/7,-2)",int((v1/7)//100*100))
    add("Conversion rate","Lead-to-customer conversion % (Won ÷ total) as a number like 0.045.","=COUNTIF(Sales_Data!J2:J201,\"Won\")/COUNTA(Sales_Data!A2:A201)",cnt(Status="Won")/N)
    add("Top source","How many leads came from LinkedIn? (then find the top source with a pivot table)","=COUNTIF(Sales_Data!I2:I201,\"LinkedIn\")",cnt(Source="LinkedIn"))
    wse = wb.create_sheet("Exercises")
    header(wse, 1, ["No.","Skill","Task","Hint (cells)","Your formula/answer"], [6,16,70,22,40])
    for i, (skill, task, formula, ans) in enumerate(ex, start=1):
        wse.cell(row=i+1, column=1, value=i); wse.cell(row=i+1, column=2, value=skill)
        wse.cell(row=i+1, column=3, value=task); wse.cell(row=i+1, column=4, value="Sales_Data" if skill not in ("TRIM","DATE","EOMONTH","DATEDIF") else "any cell")
        wse.cell(row=i+1, column=3).alignment = Alignment(wrap_text=True)
    wb.save(out("06-EXCEL-FOR-BDA/workbooks/01_Excel_Practice.xlsx"))
    KEY["practice"] = [{"no": i+1, "skill": s, "task": t, "formula": f, "answer": (a.isoformat() if isinstance(a, dt.date) else a)} for i, (s, t, f, a) in enumerate(ex)]
    write_csv("06-EXCEL-FOR-BDA/datasets/leads_200.csv", leads, LEAD_H)
    write_csv("06-EXCEL-FOR-BDA/datasets/messy_data.csv", messy, mh)

# ------------------------------------------------------------------ 2. Lead management (Project 1)
def build_lead_mgmt():
    leads = D.leads(200)
    wb = Workbook()
    ws = wb.active; ws.title = "Leads"
    H = LEAD_H + ["Conversion Status","Days Since Contact","Follow-up Flag"]
    header(ws, 1, H, LEAD_W + [16,14,14])
    put_rows(ws, leads, LEAD_H, datecols=("Last Contact","Next Follow-up"), moneycols=("Expected Value",))
    n = len(leads)
    for r in range(2, n + 2):
        ws[f"O{r}"] = f'=IF(J{r}="Won","Converted",IF(J{r}="Lost","Lost","Open"))'
        ws[f"P{r}"] = f'=IF(L{r}="","",Settings!$B$1-L{r})'
        ws[f"Q{r}"] = f'=IF(OR(J{r}="Won",J{r}="Lost"),"Closed",IF(M{r}="","No date",IF(M{r}<Settings!$B$1,"Overdue",IF(M{r}=Settings!$B$1,"Due today","On track"))))'
    ws.freeze_panes = "C2"; ws.auto_filter.ref = f"A1:Q{n+1}"
    ws.conditional_formatting.add(f"Q2:Q{n+1}", CellIsRule(operator="equal", formula=['"Overdue"'], fill=PatternFill("solid", bgColor="F8CBAD"), font=Font(color="9C0006", bold=True)))
    ws.conditional_formatting.add(f"Q2:Q{n+1}", CellIsRule(operator="equal", formula=['"Due today"'], fill=PatternFill("solid", bgColor="FFE699")))
    ws.conditional_formatting.add(f"K2:K{n+1}", CellIsRule(operator="equal", formula=['"High"'], font=Font(color="C00000", bold=True)))
    st = wb.create_sheet("Settings")
    st["A1"] = "As-of date (replace with =TODAY() for live use)"; st["B1"] = D.ASOF; st["B1"].number_format = DATE_FMT
    st.column_dimensions["A"].width = 46; st.column_dimensions["B"].width = 14
    for c, (title, items) in enumerate([("Status", D.STATUSES), ("Priority", D.PRIORITIES), ("Source", D.SOURCES)], start=4):
        st.cell(row=1, column=c, value=title).font = Font(bold=True)
        for i, it in enumerate(items, start=2):
            st.cell(row=i, column=c, value=it)
        st.column_dimensions[get_column_letter(c)].width = 16
    for col, rng_ in (("J", "$D$2:$D$9"), ("K", "$E$2:$E$4"), ("I", "$F$2:$F$8")):
        dv = DataValidation(type="list", formula1=f"=Settings!{rng_}", allow_blank=True)
        dv.add(f"{col}2:{col}1000"); ws.add_data_validation(dv)
    sm = wb.create_sheet("Summary", 0)
    sm["A1"] = "Lead Management System – Summary"; sm["A1"].font = Font(bold=True, size=14)
    rows = [("Total leads", f"=COUNTA(Leads!A2:A{n+1})"), ("Open leads", f'=COUNTIF(Leads!O2:O{n+1},"Open")'),
            ("Won (converted)", f'=COUNTIF(Leads!O2:O{n+1},"Converted")'), ("Lost", f'=COUNTIF(Leads!O2:O{n+1},"Lost")'),
            ("Conversion rate (Won ÷ Total)", "=B5/B3"), ("Open pipeline value (₹)", f'=SUMIFS(Leads!N2:N{n+1},Leads!O2:O{n+1},"Open")'),
            ("Won value (₹)", f'=SUMIFS(Leads!N2:N{n+1},Leads!O2:O{n+1},"Converted")'), ("Overdue follow-ups", f'=COUNTIF(Leads!Q2:Q{n+1},"Overdue")'),
            ("Follow-ups due today", f'=COUNTIF(Leads!Q2:Q{n+1},"Due today")')]
    for i, (k, f) in enumerate(rows, start=3):
        sm.cell(row=i, column=1, value=k); c = sm.cell(row=i, column=2, value=f); c.fill = KPI_FILL
    sm["B7"].number_format = "0.0%"; sm["B8"].number_format = INR; sm["B9"].number_format = INR
    sm["A14"] = "By status"; sm["A14"].font = Font(bold=True)
    header(sm, 15, ["Status","Leads","Expected value (₹)"], [30, 14, 20])
    for i, s in enumerate(D.STATUSES, start=16):
        sm[f"A{i}"] = s; sm[f"B{i}"] = f"=COUNTIF(Leads!J2:J{n+1},A{i})"; sm[f"C{i}"] = f"=SUMIFS(Leads!N2:N{n+1},Leads!J2:J{n+1},A{i})"; sm[f"C{i}"].number_format = INR
    sm["A26"] = "By source"; sm["A26"].font = Font(bold=True)
    header(sm, 27, ["Source","Leads","Won","Conversion %"], [30, 14, 14, 16])
    for i, s in enumerate(D.SOURCES, start=28):
        sm[f"A{i}"] = s; sm[f"B{i}"] = f"=COUNTIF(Leads!I2:I{n+1},A{i})"
        sm[f"C{i}"] = f'=COUNTIFS(Leads!I2:I{n+1},A{i},Leads!J2:J{n+1},"Won")'; sm[f"D{i}"] = f"=IFERROR(C{i}/B{i},0)"; sm[f"D{i}"].number_format = "0.0%"
    ch = BarChart(); ch.title = "Leads by status"; ch.y_axis.title = "Leads"
    ch.add_data(Reference(sm, min_col=2, min_row=15, max_row=23), titles_from_data=True); ch.set_categories(Reference(sm, min_col=1, min_row=16, max_row=23))
    ch.height, ch.width = 8, 16; sm.add_chart(ch, "F3")
    wb.save(out("13-INDUSTRY-PROJECTS/project-1-lead-management/Lead_Management_System.xlsx"))
    wr = [x for x in leads]
    won = sum(1 for x in wr if x["Status"] == "Won"); lost = sum(1 for x in wr if x["Status"] == "Lost")
    KEY["lead_mgmt"] = {"total": n, "open": n-won-lost, "won": won, "lost": lost, "conv": won/n,
        "open_value": sum(x["Expected Value"] for x in wr if x["Status"] not in ("Won","Lost")),
        "won_value": sum(x["Expected Value"] for x in wr if x["Status"] == "Won"),
        "overdue": sum(1 for x in wr if x["Status"] not in ("Won","Lost") and x["Next Follow-up"] and x["Next Follow-up"] < D.ASOF),
        "due_today": sum(1 for x in wr if x["Status"] not in ("Won","Lost") and x["Next Follow-up"] == D.ASOF)}

# ------------------------------------------------------------------ 3. Sales dashboard (Project 2)
def build_dashboard():
    act = D.activity(); tg = D.monthly_targets()
    AH = ["Date","BDA","Calls Made","Calls Connected","Qualified Leads","Meetings Booked","Conversions","Revenue"]
    wb = Workbook()
    ds = wb.create_sheet("Data")
    header(ds, 1, AH + ["Month"], [13,14,11,13,13,13,12,12,8])
    put_rows(ds, act, AH, datecols=("Date",), moneycols=("Revenue",))
    n = len(act)
    for r in range(2, n + 2):
        ds[f"I{r}"] = f"=MONTH(A{r})"
    ds.freeze_panes = "A2"; ds.auto_filter.ref = f"A1:I{n+1}"
    tw = wb.create_sheet("Targets")
    header(tw, 1, ["BDA","Monthly Revenue Target (₹)"], [18, 28])
    for i, b in enumerate(D.BDAS, start=2):
        tw[f"A{i}"] = b; tw[f"B{i}"] = tg[b]; tw[f"B{i}"].number_format = INR
    d = wb["Sheet"]; d.title = "Dashboard"; wb.move_sheet("Dashboard", offset=-2)
    d["A1"] = "Sales Performance Dashboard – Sep to Nov 2026 (fictional data)"; d["A1"].font = Font(bold=True, size=14)
    last = n + 1
    kp = [("Calls made", f"=SUM(Data!C2:C{last})"), ("Calls connected", f"=SUM(Data!D2:D{last})"), ("Connect rate", "=B4/B3"),
          ("Qualified leads", f"=SUM(Data!E2:E{last})"), ("Meetings booked", f"=SUM(Data!F2:F{last})"), ("Conversions", f"=SUM(Data!G2:G{last})"),
          ("Revenue (₹)", f"=SUM(Data!H2:H{last})"), ("Meeting → deal %", "=B8/B7"), ("Avg deal size (₹)", "=IFERROR(B9/B8,0)")]
    for i, (k, f) in enumerate(kp, start=3):
        d.cell(row=i, column=1, value=k).font = Font(bold=True); c = d.cell(row=i, column=2, value=f); c.fill = KPI_FILL
    d["B5"].number_format = "0.0%"; d["B10"].number_format = "0.0%"; d["B9"].number_format = INR; d["B11"].number_format = INR
    d.column_dimensions["A"].width = 22
    header(d, 14, ["BDA","Calls","Connected","Connect %","Qualified","Meetings","Conversions","Revenue (₹)","Target 3 mo (₹)","Achievement %","Status"], [22,10,11,11,11,11,12,14,15,14,12])
    for i, b in enumerate(D.BDAS, start=15):
        d[f"A{i}"] = b
        for col, src in zip("BCEFGH", "CDEFGH"):
            pass
        d[f"B{i}"] = f"=SUMIFS(Data!C$2:C${last},Data!$B$2:$B${last},$A{i})"
        d[f"C{i}"] = f"=SUMIFS(Data!D$2:D${last},Data!$B$2:$B${last},$A{i})"
        d[f"D{i}"] = f"=IFERROR(C{i}/B{i},0)"; d[f"D{i}"].number_format = "0.0%"
        d[f"E{i}"] = f"=SUMIFS(Data!E$2:E${last},Data!$B$2:$B${last},$A{i})"
        d[f"F{i}"] = f"=SUMIFS(Data!F$2:F${last},Data!$B$2:$B${last},$A{i})"
        d[f"G{i}"] = f"=SUMIFS(Data!G$2:G${last},Data!$B$2:$B${last},$A{i})"
        d[f"H{i}"] = f"=SUMIFS(Data!H$2:H${last},Data!$B$2:$B${last},$A{i})"; d[f"H{i}"].number_format = INR
        d[f"I{i}"] = f"=VLOOKUP(A{i},Targets!$A$2:$B$7,2,FALSE)*3"; d[f"I{i}"].number_format = INR
        d[f"J{i}"] = f"=IFERROR(H{i}/I{i},0)"; d[f"J{i}"].number_format = "0.0%"
        d[f"K{i}"] = f'=IF(J{i}>=1,"Achieved",IF(J{i}>=0.8,"Near target","Behind"))'
    d["A21"] = "Total"; d["A21"].font = Font(bold=True)
    for col in "BCEFGHI":
        d[f"{col}21"] = f"=SUM({col}15:{col}20)"; d[f"{col}21"].font = Font(bold=True)
    d["H21"].number_format = INR; d["I21"].number_format = INR
    d["J21"] = "=IFERROR(H21/I21,0)"; d["J21"].number_format = "0.0%"
    d.conditional_formatting.add("K15:K20", CellIsRule(operator="equal", formula=['"Behind"'], fill=PatternFill("solid", bgColor="F8CBAD")))
    d.conditional_formatting.add("K15:K20", CellIsRule(operator="equal", formula=['"Achieved"'], fill=PatternFill("solid", bgColor="C6E0B4")))
    header(d, 24, ["Month","Calls","Connected","Meetings","Conversions","Revenue (₹)","Team target (₹)","Achievement %"])
    for i, (m, nm) in enumerate([(9, "Sep"), (10, "Oct"), (11, "Nov")], start=25):
        d[f"A{i}"] = m
        d[f"B{i}"] = f"=SUMIFS(Data!C$2:C${last},Data!$I$2:$I${last},$A{i})"
        d[f"C{i}"] = f"=SUMIFS(Data!D$2:D${last},Data!$I$2:$I${last},$A{i})"
        d[f"D{i}"] = f"=SUMIFS(Data!F$2:F${last},Data!$I$2:$I${last},$A{i})"
        d[f"E{i}"] = f"=SUMIFS(Data!G$2:G${last},Data!$I$2:$I${last},$A{i})"
        d[f"F{i}"] = f"=SUMIFS(Data!H$2:H${last},Data!$I$2:$I${last},$A{i})"; d[f"F{i}"].number_format = INR
        d[f"G{i}"] = "=SUM(Targets!$B$2:$B$7)"; d[f"G{i}"].number_format = INR
        d[f"H{i}"] = f"=IFERROR(F{i}/G{i},0)"; d[f"H{i}"].number_format = "0.0%"
    d["A29"] = "Funnel (team, 3 months)"; d["A29"].font = Font(bold=True)
    for i, (k, f) in enumerate([("Calls","=B3"),("Connected","=B4"),("Qualified","=B6"),("Meetings","=B7"),("Conversions","=B8")], start=30):
        d[f"A{i}"] = k; d[f"B{i}"] = f
    c1 = BarChart(); c1.type = "col"; c1.title = "Revenue vs target by BDA (3 months)"
    c1.add_data(Reference(d, min_col=8, min_row=14, max_row=20), titles_from_data=True)
    c1.add_data(Reference(d, min_col=9, min_row=14, max_row=20), titles_from_data=True)
    c1.set_categories(Reference(d, min_col=1, min_row=15, max_row=20)); c1.height, c1.width = 8, 16; d.add_chart(c1, "M3")
    c2 = BarChart(); c2.type = "col"; c2.title = "Monthly revenue vs team target"
    c2.add_data(Reference(d, min_col=6, min_row=24, max_row=27), titles_from_data=True)
    c2.add_data(Reference(d, min_col=7, min_row=24, max_row=27), titles_from_data=True)
    c2.set_categories(Reference(d, min_col=1, min_row=25, max_row=27)); c2.height, c2.width = 8, 16; d.add_chart(c2, "M20")
    c3 = BarChart(); c3.type = "bar"; c3.title = "Sales funnel (3 months)"
    c3.add_data(Reference(d, min_col=2, min_row=30, max_row=34), titles_from_data=False); c3.set_categories(Reference(d, min_col=1, min_row=30, max_row=34))
    c3.legend = None; c3.height, c3.width = 8, 16; d.add_chart(c3, "M37")
    pg = wb.create_sheet("Pivot_Guide")
    steps = ["How to build the same report with a PivotTable (Excel / Google Sheets):",
        "1. Click any cell in the Data sheet > Insert > PivotTable > New worksheet.",
        "2. Rows: BDA. Values: Sum of Calls Made, Calls Connected, Meetings Booked, Conversions, Revenue.",
        "3. Add Month to Columns to get monthly performance by BDA.",
        "4. Insert > PivotChart > Clustered column to chart revenue by BDA.",
        "5. Insert Slicers for BDA and Month. Compare the pivot totals with the Dashboard formulas – they must match.",
        "Note: openpyxl cannot generate PivotTables, so this workbook includes SUMIFS summaries and these steps instead."]
    for i, s in enumerate(steps, start=1): pg.cell(row=i, column=1, value=s)
    pg.column_dimensions["A"].width = 110
    wb.save(out("13-INDUSTRY-PROJECTS/project-2-sales-dashboard/Sales_Performance_Dashboard.xlsx"))
    tot = lambda k: sum(x[k] for x in act)
    per = {b: {k: sum(x[k] for x in act if x["BDA"] == b) for k in AH[2:]} for b in D.BDAS}
    mon = {m: {k: sum(x[k] for x in act if x["Date"].month == m) for k in AH[2:]} for m in (9, 10, 11)}
    KEY["dashboard"] = {"calls": tot("Calls Made"), "connected": tot("Calls Connected"), "qualified": tot("Qualified Leads"), "meetings": tot("Meetings Booked"),
                        "conversions": tot("Conversions"), "revenue": tot("Revenue"), "per_bda": per, "monthly": mon, "targets": tg}
    write_csv("06-EXCEL-FOR-BDA/datasets/daily_activity_sep_nov_2026.csv", act, AH)

# ------------------------------------------------------------------ 4. Tracker pack
def build_trackers():
    leads = D.leads(200); act = D.activity(); pipe = D.pipeline(); cust = D.customers()
    wb = Workbook(); wb.remove(wb.active)
    lists = wb.create_sheet("Lists")
    lists["A1"] = "As-of date"; lists["B1"] = D.ASOF; lists["B1"].number_format = DATE_FMT
    lists["A3"] = "Stage"; lists["B3"] = "Probability"
    for c in ("A3","B3"): lists[c].font = Font(bold=True)
    for i, (s, p) in enumerate(D.STAGE_PROB.items(), start=4):
        lists[f"A{i}"] = s; lists[f"B{i}"] = p; lists[f"B{i}"].number_format = "0%"
    outcomes = ["Not answered","Connected - Interested","Connected - Not interested","Callback requested","Wrong number"]
    lists["D3"] = "Call outcome"; lists["D3"].font = Font(bold=True)
    for i, o in enumerate(outcomes, start=4): lists[f"D{i}"] = o
    lists.column_dimensions["A"].width = 18; lists.column_dimensions["D"].width = 28
    # Daily calling tracker (template + sample)
    cw = wb.create_sheet("Daily_Calling_Tracker", 0)
    cw["A1"] = "Daily Calling Tracker (sample day shown; clear rows 8+ to reuse)"; cw["A1"].font = Font(bold=True, size=13)
    cw["A3"] = "Total calls"; cw["B3"] = "=COUNTA(A8:A57)"
    cw["A4"] = "Connected"; cw["B4"] = '=COUNTIF(D8:D57,"Connected*")'
    cw["A5"] = "Connect rate"; cw["B5"] = "=IFERROR(B4/B3,0)"; cw["B5"].number_format = "0.0%"
    cw["D3"] = "Interested"; cw["E3"] = '=COUNTIF(D8:D57,"Connected - Interested")'
    cw["D4"] = "Callbacks"; cw["E4"] = '=COUNTIF(D8:D57,"Callback requested")'
    cw["D5"] = "Talk time (min)"; cw["E5"] = "=SUM(E8:E57)"
    for c in ("B3","B4","B5","E3","E4","E5"): cw[c].fill = KPI_FILL
    header(cw, 7, ["Contact / Company","Phone","Time","Outcome","Duration (min)","Notes","Next step","Next date"], [28,13,8,28,14,34,24,13])
    r = D.rng(9); sample = leads[:30]
    for i, x in enumerate(sample, start=8):
        outc = r.choices(outcomes, [30,14,22,16,4])[0]
        cw[f"A{i}"] = f"{x['Lead Name']} / {x['Company']}"; cw[f"B{i}"] = x["Phone"]
        cw[f"C{i}"] = dt.time(10 + (i - 8) // 10, ((i - 8) * 6) % 60); cw[f"C{i}"].number_format = "hh:mm"
        cw[f"D{i}"] = outc
        cw[f"E{i}"] = 0 if outc in ("Not answered","Wrong number") else r.randint(2, 12)
        cw[f"G{i}"] = {"Not answered":"Retry tomorrow","Connected - Interested":"Send demo link","Connected - Not interested":"Close / nurture","Callback requested":"Call back","Wrong number":"Remove from list"}[outc]
        cw[f"H{i}"] = D.ASOF + dt.timedelta(days=r.randint(1, 5)); cw[f"H{i}"].number_format = DATE_FMT
    dv = DataValidation(type="list", formula1="=Lists!$D$4:$D$8", allow_blank=True); dv.add("D8:D57"); cw.add_data_validation(dv)
    cw.freeze_panes = "A8"
    sample_out = {"calls": 30, "connected": None}
    # Follow-up tracker
    fw = wb.create_sheet("Follow_up_Tracker", 1)
    fh = ["Lead ID","Lead Name","Company","Status","Next Follow-up","Days to follow-up","Flag"]
    header(fw, 1, fh, [9,20,24,15,14,16,14])
    fl = [x for x in leads if x["Status"] not in ("Won","Lost") and x["Next Follow-up"]][:40]
    for i, x in enumerate(fl, start=2):
        fw[f"A{i}"] = x["Lead ID"]; fw[f"B{i}"] = x["Lead Name"]; fw[f"C{i}"] = x["Company"]; fw[f"D{i}"] = x["Status"]
        fw[f"E{i}"] = x["Next Follow-up"]; fw[f"E{i}"].number_format = DATE_FMT
        fw[f"F{i}"] = f"=E{i}-Lists!$B$1"
        fw[f"G{i}"] = f'=IF(F{i}<0,"Overdue",IF(F{i}=0,"Due today",IF(F{i}<=3,"This week","Later")))'
    fw.conditional_formatting.add(f"G2:G{len(fl)+1}", CellIsRule(operator="equal", formula=['"Overdue"'], fill=PatternFill("solid", bgColor="F8CBAD")))
    fw["I1"] = "Overdue"; fw["J1"] = f'=COUNTIF(G2:G{len(fl)+1},"Overdue")'; fw["I2"] = "Due today"; fw["J2"] = f'=COUNTIF(G2:G{len(fl)+1},"Due today")'
    fw.freeze_panes = "A2"
    # Pipeline
    pw = wb.create_sheet("Pipeline", 2)
    ph = ["Deal ID","Company","Industry","Owner","Stage","Deal Value","Probability","Weighted Value","Created","Expected Close","Age (days)","Open/Closed"]
    header(pw, 1, ph, [9,24,15,14,15,13,12,15,13,14,11,12])
    for i, x in enumerate(pipe, start=2):
        for c, k in enumerate(["Deal ID","Company","Industry","Owner","Stage","Deal Value"], start=1): pw.cell(row=i, column=c, value=x[k])
        pw[f"F{i}"].number_format = INR
        pw[f"G{i}"] = f"=VLOOKUP(E{i},Lists!$A$4:$B$11,2,FALSE)"; pw[f"G{i}"].number_format = "0%"
        pw[f"H{i}"] = f"=F{i}*G{i}"; pw[f"H{i}"].number_format = INR
        pw[f"I{i}"] = x["Created"]; pw[f"J{i}"] = x["Expected Close"]
        for c in ("I","J"): pw[f"{c}{i}"].number_format = DATE_FMT
        pw[f"K{i}"] = f"=Lists!$B$1-I{i}"
        pw[f"L{i}"] = f'=IF(OR(E{i}="Won",E{i}="Lost"),"Closed","Open")'
    pn = len(pipe) + 1
    pw["N1"] = "Stage"; pw["O1"] = "Deals"; pw["P1"] = "Value (₹)"; pw["Q1"] = "Weighted (₹)"
    for c in ("N1","O1","P1","Q1"): pw[c].font = Font(bold=True)
    for i, s in enumerate(D.STAGE_PROB, start=2):
        pw[f"N{i}"] = s; pw[f"O{i}"] = f"=COUNTIF(E2:E{pn},N{i})"; pw[f"P{i}"] = f"=SUMIFS(F2:F{pn},E2:E{pn},N{i})"; pw[f"Q{i}"] = f"=SUMIFS(H2:H{pn},E2:E{pn},N{i})"
        pw[f"P{i}"].number_format = INR; pw[f"Q{i}"].number_format = INR
    pw["N11"] = "Open pipeline (₹)"; pw["P11"] = f'=SUMIFS(F2:F{pn},L2:L{pn},"Open")'; pw["N12"] = "Open weighted forecast (₹)"; pw["P12"] = f'=SUMIFS(H2:H{pn},L2:L{pn},"Open")'
    pw["P11"].number_format = INR; pw["P12"].number_format = INR
    pw.column_dimensions["N"].width = 26; pw.freeze_panes = "A2"
    # Target vs achievement
    tw = wb.create_sheet("Target_vs_Achievement", 3)
    th = ["Month","BDA","Target (₹)","Achieved (₹)","Achievement %","Shortfall (₹)","Status"]
    header(tw, 1, th, [10,16,14,14,15,14,14])
    tg = D.monthly_targets(); rr = D.rng(11); row = 2
    mon_sales = {}
    for x in act:
        mon_sales[(x["Date"].month, x["BDA"])] = mon_sales.get((x["Date"].month, x["BDA"]), 0) + x["Revenue"]
    tv_rows = []
    for m, nm in [(6,"Jun"),(7,"Jul"),(8,"Aug"),(9,"Sep"),(10,"Oct"),(11,"Nov")]:
        for b in D.BDAS:
            ach = mon_sales.get((m, b)) or int(round(tg[b] * rr.uniform(0.6, 1.2) / 1000.0) * 1000)
            tw[f"A{row}"] = f"{nm}-2026"; tw[f"B{row}"] = b; tw[f"C{row}"] = tg[b]; tw[f"D{row}"] = ach
            tw[f"E{row}"] = f"=D{row}/C{row}"; tw[f"F{row}"] = f"=MAX(0,C{row}-D{row})"
            tw[f"G{row}"] = f'=IFS(E{row}>=1,"Achieved",E{row}>=0.8,"Near target",TRUE,"Behind")'
            for c in ("C","D","F"): tw[f"{c}{row}"].number_format = INR
            tw[f"E{row}"].number_format = "0.0%"
            tv_rows.append((nm, b, tg[b], ach)); row += 1
    tw["I1"] = "BDA"; tw["J1"] = "6-mo target"; tw["K1"] = "6-mo achieved"; tw["L1"] = "Achievement %"
    for c in ("I1","J1","K1","L1"): tw[c].font = Font(bold=True)
    for i, b in enumerate(D.BDAS, start=2):
        tw[f"I{i}"] = b; tw[f"J{i}"] = f"=SUMIFS(C2:C{row-1},B2:B{row-1},I{i})"; tw[f"K{i}"] = f"=SUMIFS(D2:D{row-1},B2:B{row-1},I{i})"; tw[f"L{i}"] = f"=K{i}/J{i}"
        tw[f"J{i}"].number_format = INR; tw[f"K{i}"].number_format = INR; tw[f"L{i}"].number_format = "0.0%"
    tw.column_dimensions["I"].width = 16; tw.freeze_panes = "A2"
    # Customer database
    cu = wb.create_sheet("Customer_Database", 4)
    ch_ = ["Customer ID","Company","Industry","City","Plan","Monthly Fee","Start Date","Renewal Date","Owner","Phone","Active","Annual Value","Days to Renewal","Renewal Flag"]
    header(cu, 1, ch_, [11,24,15,13,10,12,13,13,14,13,8,13,14,14])
    put_rows(cu, cust, ch_[:11], datecols=("Start Date","Renewal Date"), moneycols=("Monthly Fee",))
    for i in range(2, len(cust) + 2):
        cu[f"L{i}"] = f"=F{i}*12"; cu[f"L{i}"].number_format = INR
        cu[f"M{i}"] = f"=H{i}-Lists!$B$1"
        cu[f"N{i}"] = f'=IF(K{i}="No","Churned",IF(M{i}<0,"Expired",IF(M{i}<=60,"Renew soon","OK")))'
    cu["P1"] = "Active customers"; cu["Q1"] = f'=COUNTIF(K2:K{len(cust)+1},"Yes")'
    cu["P2"] = "MRR of active (₹)"; cu["Q2"] = f'=SUMIFS(F2:F{len(cust)+1},K2:K{len(cust)+1},"Yes")'; cu["Q2"].number_format = INR
    cu["P3"] = "Renew soon"; cu["Q3"] = f'=COUNTIF(N2:N{len(cust)+1},"Renew soon")'
    cu.freeze_panes = "C2"
    # Lead source analysis
    ld = wb.create_sheet("Leads_Data")
    header(ld, 1, LEAD_H, LEAD_W); put_rows(ld, leads, LEAD_H, datecols=("Last Contact","Next Follow-up"), moneycols=("Expected Value",))
    ls = wb.create_sheet("Lead_Source_Analysis", 5)
    header(ls, 1, ["Source","Leads","Won","Conversion %","Total expected value (₹)","Avg expected value (₹)","Won value (₹)"], [14,10,10,14,22,22,16])
    for i, s in enumerate(D.SOURCES, start=2):
        ls[f"A{i}"] = s; ls[f"B{i}"] = f"=COUNTIF(Leads_Data!I2:I201,A{i})"
        ls[f"C{i}"] = f'=COUNTIFS(Leads_Data!I2:I201,A{i},Leads_Data!J2:J201,"Won")'
        ls[f"D{i}"] = f"=IFERROR(C{i}/B{i},0)"; ls[f"D{i}"].number_format = "0.0%"
        ls[f"E{i}"] = f"=SUMIFS(Leads_Data!N2:N201,Leads_Data!I2:I201,A{i})"
        ls[f"F{i}"] = f"=IFERROR(AVERAGEIF(Leads_Data!I2:I201,A{i},Leads_Data!N2:N201),0)"
        ls[f"G{i}"] = f'=SUMIFS(Leads_Data!N2:N201,Leads_Data!I2:I201,A{i},Leads_Data!J2:J201,"Won")'
        for c in "EFG": ls[f"{c}{i}"].number_format = INR
    bc = BarChart(); bc.title = "Leads and wins by source"
    bc.add_data(Reference(ls, min_col=2, max_col=3, min_row=1, max_row=8), titles_from_data=True); bc.set_categories(Reference(ls, min_col=1, min_row=2, max_row=8))
    bc.height, bc.width = 8, 16; ls.add_chart(bc, "A11")
    # Employee performance
    ep = wb.create_sheet("Employee_Performance", 6)
    eh = ["BDA","Calls","Connected","Meetings","Conversions","Revenue (₹)","Connect %","Meeting per 100 calls","Conversion % (of meetings)","Revenue per call (₹)","Revenue rank"]
    header(ep, 1, eh, [16,10,11,10,12,14,11,14,16,15,12])
    per = {b: {k: sum(x[k] for x in act if x["BDA"] == b) for k in ("Calls Made","Calls Connected","Meetings Booked","Conversions","Revenue")} for b in D.BDAS}
    for i, b in enumerate(D.BDAS, start=2):
        p = per[b]
        ep[f"A{i}"] = b; ep[f"B{i}"] = p["Calls Made"]; ep[f"C{i}"] = p["Calls Connected"]; ep[f"D{i}"] = p["Meetings Booked"]; ep[f"E{i}"] = p["Conversions"]; ep[f"F{i}"] = p["Revenue"]
        ep[f"G{i}"] = f"=C{i}/B{i}"; ep[f"H{i}"] = f"=D{i}/B{i}*100"; ep[f"I{i}"] = f"=IFERROR(E{i}/D{i},0)"; ep[f"J{i}"] = f"=F{i}/B{i}"; ep[f"K{i}"] = f"=RANK(F{i},F$2:F$7)"
        for c in ("G","I"): ep[f"{c}{i}"].number_format = "0.0%"
        ep[f"H{i}"].number_format = "0.0"; ep[f"J{i}"].number_format = INR; ep[f"F{i}"].number_format = INR
    ep["A9"] = "Values for Calls–Revenue are totals for Sep–Nov 2026 (fictional)."
    wb.save(out("06-EXCEL-FOR-BDA/workbooks/02_BDA_Tracker_Pack.xlsx"))
    wp = pipe
    open_ = [x for x in wp if x["Stage"] not in ("Won","Lost")]
    KEY["trackers"] = {"pipeline_open_value": sum(x["Deal Value"] for x in open_),
        "pipeline_weighted": sum(x["Deal Value"] * D.STAGE_PROB[x["Stage"]] for x in open_),
        "stage_counts": {s: sum(1 for x in wp if x["Stage"] == s) for s in D.STAGE_PROB},
        "source_leads": {s: sum(1 for x in leads if x["Source"] == s) for s in D.SOURCES},
        "source_won": {s: sum(1 for x in leads if x["Source"] == s and x["Status"] == "Won") for s in D.SOURCES},
        "active_customers": sum(1 for x in cust if x["Active"] == "Yes"),
        "mrr_active": sum(x["Monthly Fee"] for x in cust if x["Active"] == "Yes"),
        "followup_overdue": sum(1 for x in fl if x["Next Follow-up"] < D.ASOF), "followup_today": sum(1 for x in fl if x["Next Follow-up"] == D.ASOF),
        "perf": per}

# ------------------------------------------------------------------ 5. Interview workbook
def build_interview_excel():
    act = [x for x in D.activity() if x["Date"].month == 11]
    leads = D.leads(60)
    AH = ["Date","BDA","Calls Made","Calls Connected","Qualified Leads","Meetings Booked","Conversions","Revenue"]
    wb = Workbook(); ws = wb.active; ws.title = "Sales_Nov"
    header(ws, 1, AH, [13,14,11,13,13,13,12,12]); put_rows(ws, act, AH, datecols=("Date",), moneycols=("Revenue",))
    ws2 = wb.create_sheet("Leads_60"); header(ws2, 1, LEAD_H, LEAD_W)
    put_rows(ws2, leads, LEAD_H, datecols=("Last Contact","Next Follow-up"), moneycols=("Expected Value",))
    ws3 = wb.create_sheet("Targets"); header(ws3, 1, ["BDA","Monthly Target (₹)"], [16, 20])
    for i, b in enumerate(D.BDAS, start=2): ws3[f"A{i}"] = b; ws3[f"B{i}"] = D.monthly_targets()[b]
    wb.save(out("14-INTERVIEW-PREPARATION/excel-interview/Interview_Excel_Dataset.xlsx"))
    n = len(act)
    rev = {b: sum(x["Revenue"] for x in act if x["BDA"] == b) for b in D.BDAS}
    KEY["interview"] = {"rows": n, "nov_revenue": sum(rev.values()), "rev_by_bda": rev, "top_bda": max(rev, key=rev.get),
                        "nov_calls": sum(x["Calls Made"] for x in act), "nov_connected": sum(x["Calls Connected"] for x in act),
                        "leads60_won": sum(1 for x in leads if x["Status"] == "Won"), "leads60_value": sum(x["Expected Value"] for x in leads)}

# ------------------------------------------------------------------ 6. Lead generation (50 leads) + CRM files
def build_leadgen_and_crm():
    g = D.leadgen_50()
    H = ["Lead ID","Company","Industry","City","Employees","Website","Contact","Designation","Trigger Event","Uses HR Software","Source","Phone"]
    wb = Workbook(); ws = wb.active; ws.title = "Leads_50"
    header(ws, 1, H + ["ICP Score (0-10)","Priority (Hot/Warm/Cold)","Next action"], [8,24,15,13,11,30,20,18,34,15,11,13,14,22,26])
    put_rows(ws, g, H); ws.freeze_panes = "C2"
    rules = wb.create_sheet("Scoring_Rules")
    for i, line in enumerate(["Product: TeamPayroll (fictional) – payroll & attendance software for companies with 20–200 employees.",
        "Score each lead 0–10:",
        "Company size: 20–200 employees = 4 points; 10–19 or 201–500 = 2 points; otherwise 0",
        "Industry in Manufacturing/Retail/Logistics/Healthcare/IT Services/Hospitality = 2 points",
        "City in Mumbai, Pune, Delhi, Gurugram, Bengaluru, Chennai, Hyderabad, Kolkata, Ahmedabad = 1 point",
        "Designation in Founder/Owner/Director/HR Manager/Operations Head/Accounts Head/General Manager = 1 point",
        "Trigger event present (anything except 'No recent news' and 'Changed owner/CEO') = 2 points",
        "Priority: 8–10 Hot, 5–7 Warm, 0–4 Cold",
        "Tip: do this with formulas (IF, AND, OR, COUNTIF) – then compare with the answer key."], start=1):
        rules.cell(row=i, column=1, value=line)
    rules.column_dimensions["A"].width = 120
    wb.save(out("08-LEAD-GENERATION/assignment/Lead_Generation_Assignment.xlsx"))
    write_csv("08-LEAD-GENERATION/assignment/leads_50.csv", g, H)
    sc = [D.icp_score(x) for x in g]
    KEY["leadgen"] = {"scores": {x["Lead ID"]: s for x, s in zip(g, sc)}, "hot": sum(1 for s in sc if s >= 8), "warm": sum(1 for s in sc if 5 <= s <= 7), "cold": sum(1 for s in sc if s <= 4)}
    # CRM import files (first 50 leads of the 200-lead set) in HubSpot/Zoho-style columns
    leads = D.leads(200)[:50]
    ch = ["First Name","Last Name","Email","Phone Number","Job Title","Company Name","City","Industry","Lead Source","Lead Status","Priority","Expected Deal Value","Next Follow-up"]
    rows = []
    for x in leads:
        fn, ln = x["Lead Name"].split(" ", 1)
        rows.append({"First Name": fn, "Last Name": ln, "Email": x["Email"], "Phone Number": x["Phone"], "Job Title": x["Designation"], "Company Name": x["Company"],
                     "City": x["City"], "Industry": x["Industry"], "Lead Source": x["Source"], "Lead Status": x["Status"], "Priority": x["Priority"],
                     "Expected Deal Value": x["Expected Value"], "Next Follow-up": x["Next Follow-up"]})
    write_csv("07-CRM-TOOLS/datasets/crm_leads_50.csv", rows, ch)
    pipe = D.pipeline()
    dh = ["Deal ID","Company","Industry","Owner","Stage","Deal Value","Created","Expected Close"]
    write_csv("07-CRM-TOOLS/datasets/crm_deals_60.csv", pipe, dh)
    cust = D.customers()
    write_csv("07-CRM-TOOLS/datasets/crm_customers_40.csv", cust, ["Customer ID","Company","Industry","City","Plan","Monthly Fee","Start Date","Renewal Date","Owner","Phone","Active"])
    KEY["crm50"] = {"by_status": {s: sum(1 for x in leads if x["Status"] == s) for s in D.STATUSES}, "total_value": sum(x["Expected Value"] for x in leads),
                    "open_value": sum(x["Expected Value"] for x in leads if x["Status"] not in ("Won","Lost")), "won": sum(1 for x in leads if x["Status"] == "Won")}

if __name__ == "__main__":
    build_practice(); build_lead_mgmt(); build_dashboard(); build_trackers(); build_interview_excel(); build_leadgen_and_crm()
    p = ROOT / "17-RESOURCES" / "scripts" / "answer_key_data.json"
    json.dump(KEY, open(p, "w"), indent=1, default=str)
    print("Built workbooks and datasets. Answer-key data:", p)
