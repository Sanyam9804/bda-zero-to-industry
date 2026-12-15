# Excel Interview Questions
Dataset: [Interview_Excel_Dataset.xlsx](Interview_Excel_Dataset.xlsx) (`Sales_Nov`, `Leads_60`, `Targets`). Key: [ANSWER_KEY.md](ANSWER_KEY.md).
## Practical tasks (30 minutes)
1 Total November revenue. 2 Total calls. 3 Connect rate. 4 Revenue per BDA (SUMIFS). 5 Top BDA (INDEX/MATCH). 6 Leads_60: count of Won. 7 Leads_60: total expected value. 8 Achievement % of the top BDA vs Targets (lookup).
## Oral formula questions
1 Difference between COUNTIF and COUNTIFS? 2 VLOOKUP vs XLOOKUP vs INDEX-MATCH? 3 How do you remove duplicates? 4 What is a PivotTable? 5 How do you find overdue follow-ups? 6 Absolute vs relative reference? 7 How do you fix #DIV/0!? 8 How do you split "Pune, Maharashtra"? 9 How do you highlight values above target? 10 How would you build a weekly sales dashboard?
## Answer pointers
1 COUNTIF one condition; COUNTIFS many. 2 VLOOKUP needs lookup column first; XLOOKUP flexible and simpler; INDEX-MATCH works in all versions. 3 Data > Remove Duplicates. 4 Summarises data by dragging fields. 5 `=COUNTIFS(next,"<"&asof,status,"Open")`. 6 `$` locks. 7 IFERROR. 8 Text to Columns or LEFT/FIND. 9 Conditional formatting. 10 Clean data → pivots by BDA/week → KPI tiles → charts → check totals.
**Evaluates:** correct formulas, clean layout, explanation. **Mistakes:** hard-coding numbers, no labels, not checking totals.
