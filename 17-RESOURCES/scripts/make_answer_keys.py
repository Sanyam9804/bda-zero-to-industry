"""Generates Excel/lead-gen/interview answer keys from answer_key_data.json so documents always match the workbooks."""
import json
from pathlib import Path
ROOT = Path(__file__).resolve().parents[2]
K = json.load(open(Path(__file__).parent / "answer_key_data.json"))
inr = lambda v: f"₹{int(round(float(v))):,}"
def w(path, text):
    p = ROOT / path; p.parent.mkdir(parents=True, exist_ok=True); p.write_text(text, encoding="utf-8")

# 1 Practice workbook
L = ["# Answer Key – 01_Excel_Practice.xlsx (Exercises sheet)", "",
     "Attempt every task first. Formulas below assume the sheet names in the workbook. All expected values were recomputed and checked by `17-RESOURCES/scripts/validate_formulas.py`.", "",
     "| # | Skill | Task | Formula | Expected answer |", "|---|---|---|---|---|"]
for it in K["practice"]:
    ans = it["answer"]
    if it["skill"] == "EOMONTH": ans = "31-Dec-2026 (serial 46387)"
    L.append(f"| {it['no']} | {it['skill']} | {it['task']} | `{it['formula']}` | {ans} |")
L += ["", "Notes: (1) Excel 365/2021 is needed for XLOOKUP, IFS, TEXTJOIN and CONCAT; in older versions use VLOOKUP, nested IF and `&`. (2) Format task 30 as a date. (3) Messy_Data cleaning steps: `=PROPER(TRIM(A2))`, Remove Duplicates (5 exact duplicate rows were added), Text to Columns on comma, `=RIGHT(SUBSTITUTE(D2," ",""),10)`, `=LOWER(E2)`."]
w("06-EXCEL-FOR-BDA/answer-keys/excel-practice-answers.md", "\n".join(L) + "\n")

# 2 Lead management
k = K["lead_mgmt"]
w("13-INDUSTRY-PROJECTS/project-1-lead-management/ANSWER_KEY.md", f"""# Answer Key – Lead Management System (Summary sheet)

As-of date in Settings!B1 = 01-Dec-2026.

| Metric | Cell | Expected |
|---|---|---|
| Total leads | B3 | {k['total']} |
| Open leads | B4 | {k['open']} |
| Won | B5 | {k['won']} |
| Lost | B6 | {k['lost']} |
| Conversion rate | B7 | {k['conv']*100:.1f}% |
| Open pipeline value | B8 | {inr(k['open_value'])} |
| Won value | B9 | {inr(k['won_value'])} |
| Overdue follow-ups | B10 | {k['overdue']} |
| Due today | B11 | {k['due_today']} |

If you change the as-of date, the overdue and due-today numbers will change.
""")

# 3 Dashboard
d = K["dashboard"]; cr = d["connected"] / d["calls"]
rows = "\n".join(f"| {b} | {p['Calls Made']:,} | {p['Calls Connected']:,} | {p['Meetings Booked']:,} | {p['Conversions']:,} | {inr(p['Revenue'])} | {inr(d['targets'][b]*3)} | {p['Revenue']/(d['targets'][b]*3)*100:.1f}% |" for b, p in d["per_bda"].items())
mrows = "\n".join(f"| {['Sep','Oct','Nov'][i]} | {d['monthly'][m]['Calls Made']:,} | {d['monthly'][m]['Meetings Booked']:,} | {d['monthly'][m]['Conversions']:,} | {inr(d['monthly'][m]['Revenue'])} | {inr(sum(d['targets'].values()))} | {d['monthly'][m]['Revenue']/sum(d['targets'].values())*100:.1f}% |" for i, m in enumerate(["9","10","11"]))
w("13-INDUSTRY-PROJECTS/project-2-sales-dashboard/ANSWER_KEY.md", f"""# Answer Key – Sales Performance Dashboard

## Team KPIs (Dashboard!B3:B11)
Calls {d['calls']:,} · Connected {d['connected']:,} (connect rate {cr*100:.1f}%) · Qualified {d['qualified']:,} · Meetings {d['meetings']:,} · Conversions {d['conversions']:,} · Revenue {inr(d['revenue'])} · Meeting→deal {d['conversions']/d['meetings']*100:.1f}% · Average deal {inr(d['revenue']/d['conversions'])}

## By BDA (3 months)
| BDA | Calls | Connected | Meetings | Conversions | Revenue | Target (3 mo) | Achievement |
|---|---|---|---|---|---|---|---|
{rows}

## By month
| Month | Calls | Meetings | Conversions | Revenue | Team target | Achievement |
|---|---|---|---|---|---|---|
{mrows}

Your PivotTable totals must equal these numbers. Interpretation prompts are in the project README.
""")

# 4 Trackers
t = K["trackers"]
srows = "\n".join(f"| {s} | {t['source_leads'][s]} | {t['source_won'][s]} | {t['source_won'][s]/t['source_leads'][s]*100:.1f}% |" for s in t["source_leads"])
prow = "\n".join(f"| {b} | {p['Calls Made']:,} | {p['Calls Connected']:,} | {p['Meetings Booked']:,} | {p['Conversions']:,} | {inr(p['Revenue'])} |" for b, p in t["perf"].items())
w("06-EXCEL-FOR-BDA/answer-keys/tracker-pack-answers.md", f"""# Answer Key – 02_BDA_Tracker_Pack.xlsx

| Sheet | Check | Expected |
|---|---|---|
| Pipeline | Open pipeline value (P11) | {inr(t['pipeline_open_value'])} |
| Pipeline | Open weighted forecast (P12) | {inr(t['pipeline_weighted'])} |
| Pipeline | Deals by stage (O2:O9) | {', '.join(f'{s} {c}' for s, c in t['stage_counts'].items())} |
| Customer_Database | Active customers (Q1) | {t['active_customers']} |
| Customer_Database | MRR of active customers (Q2) | {inr(t['mrr_active'])} |
| Follow_up_Tracker | Overdue (J1) / Due today (J2) | {t['followup_overdue']} / {t['followup_today']} |

## Lead_Source_Analysis
| Source | Leads | Won | Conversion |
|---|---|---|---|
{srows}

Interpretation: rank sources by **conversion %** and by **won value**, not by lead count alone. A source with many leads and almost no wins costs time.

## Employee_Performance (Sep–Nov totals)
| BDA | Calls | Connected | Meetings | Conversions | Revenue |
|---|---|---|---|---|---|
{prow}
""")

# 5 Lead gen
lg = K["leadgen"]
srt = sorted(lg["scores"].items(), key=lambda kv: (-kv[1], kv[0]))
lrows = "\n".join(f"| {i} | {s} | {'Hot' if s>=8 else 'Warm' if s>=5 else 'Cold'} |" for i, s in srt)
w("08-LEAD-GENERATION/assignment/ANSWER_KEY.md", f"""# Answer Key – Lead Generation Assignment (50 leads)

Scoring rule: see `Scoring_Rules` sheet. Totals: **Hot {lg['hot']} · Warm {lg['warm']} · Cold {lg['cold']}**.

| Lead ID | ICP score | Priority |
|---|---|---|
{lrows}

Next-action guide: Hot → call decision-maker within 24 hours and propose a demo. Warm → research trigger, send personalised email + one call. Cold → add to a monthly nurture list; do not call repeatedly.
""")

# 6 Interview
iv = K["interview"]
w("14-INTERVIEW-PREPARATION/excel-interview/ANSWER_KEY.md", f"""# Answer Key – Interview_Excel_Dataset.xlsx

Sheets: `Sales_Nov` ({iv['rows']} rows, Nov 2026), `Leads_60`, `Targets`.

| Q | Formula idea | Expected |
|---|---|---|
| 1 Total November revenue | `=SUM(Sales_Nov!H2:H{iv['rows']+1})` | {inr(iv['nov_revenue'])} |
| 2 Total calls | `=SUM(Sales_Nov!C2:C{iv['rows']+1})` | {iv['nov_calls']:,} |
| 3 Connect rate | `=SUM(D:D)/SUM(C:C)` (use ranges) | {iv['nov_connected']/iv['nov_calls']*100:.1f}% |
| 4 Revenue of each BDA | `=SUMIFS(Sales_Nov!H:H,Sales_Nov!B:B,"<name>")` | {'; '.join(f'{b}: {inr(v)}' for b, v in iv['rev_by_bda'].items())} |
| 5 Top BDA | `=INDEX(names,MATCH(MAX(revs),revs,0))` | {iv['top_bda']} |
| 6 Leads_60: number Won | `=COUNTIF(Leads_60!J2:J61,"Won")` | {iv['leads60_won']} |
| 7 Leads_60: total expected value | `=SUM(Leads_60!N2:N61)` | {inr(iv['leads60_value'])} |
| 8 Target achievement of top BDA | revenue ÷ `VLOOKUP(name,Targets!A:B,2,0)` | {iv['rev_by_bda'][iv['top_bda']]/ {'Neha Rao':450000,'Arjun Mehta':380000,'Priya Nair':500000,'Rohan Das':320000,'Sneha Iyer':420000,'Karan Singh':400000}[iv['top_bda']]*100:.1f}% |
""")
c = K["crm50"]
w("07-CRM-TOOLS/datasets/ANSWER_KEY.md", f"""# Answer Key – crm_leads_50.csv

Leads by status: {', '.join(f'{s} {n}' for s, n in c['by_status'].items())}.
Total expected value {inr(c['total_value'])}; open pipeline value {inr(c['open_value'])}; won leads {c['won']}.
Use these to confirm your CRM import and report are correct.
""")
print("answer keys written")
