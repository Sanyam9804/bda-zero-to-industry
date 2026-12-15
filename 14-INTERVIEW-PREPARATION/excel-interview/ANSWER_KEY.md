# Answer Key – Interview_Excel_Dataset.xlsx

Sheets: `Sales_Nov` (126 rows, Nov 2026), `Leads_60`, `Targets`.

| Q | Formula idea | Expected |
|---|---|---|
| 1 Total November revenue | `=SUM(Sales_Nov!H2:H127)` | ₹752,000 |
| 2 Total calls | `=SUM(Sales_Nov!C2:C127)` | 7,524 |
| 3 Connect rate | `=SUM(D:D)/SUM(C:C)` (use ranges) | 32.7% |
| 4 Revenue of each BDA | `=SUMIFS(Sales_Nov!H:H,Sales_Nov!B:B,"<name>")` | Neha Rao: ₹310,000; Arjun Mehta: ₹85,500; Priya Nair: ₹198,000; Rohan Das: ₹66,000; Sneha Iyer: ₹72,000; Karan Singh: ₹20,500 |
| 5 Top BDA | `=INDEX(names,MATCH(MAX(revs),revs,0))` | Neha Rao |
| 6 Leads_60: number Won | `=COUNTIF(Leads_60!J2:J61,"Won")` | 5 |
| 7 Leads_60: total expected value | `=SUM(Leads_60!N2:N61)` | ₹6,836,000 |
| 8 Target achievement of top BDA | revenue ÷ `VLOOKUP(name,Targets!A:B,2,0)` | 68.9% |
