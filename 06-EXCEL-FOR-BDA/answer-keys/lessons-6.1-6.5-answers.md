# Answers – Lessons 6.1–6.5 Questions
## 6.1
Beginner: 1 Column D, row 7. 2 Workbook = file; worksheet = tab. 3 Absolute reference; won't change when copied. 4 View > Freeze Panes > Freeze Top Row. 5 Show only rows that match criteria.
Intermediate: 1 Auto-expands, filters, structured refs. 2 Data Validation > List > source `High,Medium,Low`. 3 They break sorting/filtering/pivots. 4 Conditional Formatting > Highlight Cells > Greater Than > 100000. 5 `$A1` locks column A only.
Advanced (sample): 1 ID, name, company, contact, source, status, priority, last contact, next follow-up, value, owner, notes + dropdowns for status/priority/source. 2 Custom DV `=COUNTIF($A:$A,A2)=1`. 3 Review > Protect Sheet > allow Use AutoFilter. 4 CF rule with formula applied to the entire row range. 5 `Table1[Column]` stays correct as rows are added.
## 6.2
Beginner: 1 `=SUM(C2:C50)`. 2 COUNT counts numbers only; COUNTA counts non-blank. 3 `=COUNTIF(E:E,"Pune")`. 4 One of two values depending on the test. 5 To hide errors like #DIV/0! with a safe value.
Intermediate: 1 `=COUNTIF(N2:N201,">100000")`. 2 `=SUMIFS(N2:N201,I2:I201,"Event",J2:J201,"Won")`. 3 `=AVERAGEIF(J2:J201,"Won",N2:N201)`. 4 `=IFS(N2>=150000,"A",N2>=70000,"B",TRUE,"C")`. 5 "Not equal to Lost".
Advanced (sample): 1 `=COUNTIFS(J2:J201,"<>Won",J2:J201,"<>Lost")`. 2 Sum two SUMIFs, or `SUMPRODUCT(((E2:E201="Pune")+(E2:E201="Mumbai"))*N2:N201)`. 3 `=COUNTIFS(M2:M201,"<"&Settings!B1,O2:O201,"Open")`. 4 `=SUMPRODUCT(F2:F61,G2:G61)` for open deals only with a condition. 5 Divisor is zero/blank; use IFERROR or IF(B2=0,0,…).
## 6.3
Beginner: 1 For exact match. 2 `=LEFT(A2,3)`. 3 Removes extra spaces. 4 TODAY gives date; NOW gives date and time. 5 Joins text.
Intermediate: 1 `=INDEX(C:C,MATCH(A2,A:A,0))`. 2 `=RIGHT(G2,4)`. 3 `=DATEDIF(A2,B2,"m")`. 4 `=ROUNDUP(34071,-2)` = 34100. 5 `=FIND("@",H2)`.
Advanced (sample): 1 `=INDEX(table,MATCH(row,rows,0),MATCH(col,cols,0))`. 2 `=XLOOKUP(A2,ids,vals,"Not found")`. 3 `=LEFT(A2,FIND(",",A2)-1)` and `=TRIM(MID(A2,FIND(",",A2)+1,50))`. 4 `=TEXTJOIN(" ",TRUE,"Hi",C2)`. 5 Result cell is formatted as a date; change to Number.
## 6.4
Beginner: 1 A tool that summarises data. 2 Rows, Columns, Values, Filters. 3 Deletes repeated rows. 4 For trends over time. 5 A button filter for pivots/tables.
Intermediate: 1 Rows BDA; Columns Month; Values Sum of Revenue. 2 Value Field Settings > Show Values As > % of Column Total. 3 Pivots don't update automatically. 4 Pivot beside a GETPIVOTDATA/regular formula `=Revenue/Target`. 5 Data > Text to Columns > Delimited > comma.
Advanced (sample): 1 Count of deals by stage and each stage ÷ previous stage. 2 KPI tiles: revenue vs target, connect rate, meetings, conversion — decision-relevant. 3 Pivot by source: lowest wins ÷ leads. 4 `=COUNTIF($A:$A,A2)>1` formatting. 5 Use it to pull a specific pivot value that survives layout changes.
## 6.5
Beginner: 1 ID, contact, source, status, dates, value. 2 To act on overdue leads. 3 Value × probability. 4 Achieved ÷ Target. 5 Position among BDAs.
Intermediate: 1 `=F2*G2`. 2 Shows which channel produces customers, not just volume. 3 `=Connected/Calls`. 4 `=MAX(0,Target-Achieved)`. 5 Data Validation list.
Advanced (sample): 1 Weighted open pipeline (₹48.5 lakh) as base; add expected close dates; adjust stage probabilities from history. 2 Small sample/random dataset; check lead quality, whether referral leads were followed up, stage definitions; do not conclude from 28 leads. 3 Compare Revenue ÷ Calls in Employee_Performance with total revenue; discuss deal size vs efficiency. 4 Add Won/Lost end dates; average Age by status. 5 Examples: improve qualification, demo quality, proposal follow-up.
