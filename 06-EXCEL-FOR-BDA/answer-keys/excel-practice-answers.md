# Answer Key – 01_Excel_Practice.xlsx (Exercises sheet)

Attempt every task first. Formulas below assume the sheet names in the workbook. All expected values were recomputed and checked by `17-RESOURCES/scripts/validate_formulas.py`.

| # | Skill | Task | Formula | Expected answer |
|---|---|---|---|---|
| 1 | COUNTA | Count total leads (Lead ID column). | `=COUNTA(Sales_Data!A2:A201)` | 200 |
| 2 | SUM | Total expected value of all leads. | `=SUM(Sales_Data!N2:N201)` | 23877500 |
| 3 | AVERAGE | Average expected value (round to nearest rupee with ROUND). | `=ROUND(AVERAGE(Sales_Data!N2:N201),0)` | 119388 |
| 4 | MAX | Highest expected value. | `=MAX(Sales_Data!N2:N201)` | 266500 |
| 5 | MIN | Lowest expected value. | `=MIN(Sales_Data!N2:N201)` | 29000 |
| 6 | COUNT | How many leads have a Last Contact date? (COUNT counts numbers/dates) | `=COUNT(Sales_Data!L2:L201)` | 158 |
| 7 | COUNTIF | How many leads have Status = Won? | `=COUNTIF(Sales_Data!J2:J201,"Won")` | 16 |
| 8 | COUNTIFS | Won leads from Mumbai. | `=COUNTIFS(Sales_Data!J2:J201,"Won",Sales_Data!E2:E201,"Mumbai")` | 1 |
| 9 | SUMIF | Total expected value from Source = Referral. | `=SUMIF(Sales_Data!I2:I201,"Referral",Sales_Data!N2:N201)` | 3386500 |
| 10 | SUMIFS | Expected value of High priority leads in Status = Qualified. | `=SUMIFS(Sales_Data!N2:N201,Sales_Data!K2:K201,"High",Sales_Data!J2:J201,"Qualified")` | 2495000 |
| 11 | IF | Lead L001: show 'Big' if expected value >= 100000 else 'Small'. | `=IF(Sales_Data!N2>=100000,"Big","Small")` | Big |
| 12 | IFS | Lead L001 tier: >=150000 'A'; >=70000 'B'; otherwise 'C'. | `=IFS(Sales_Data!N2>=150000,"A",Sales_Data!N2>=70000,"B",TRUE,"C")` | A |
| 13 | AND | Lead L001: 'Call now' if Priority=High AND Status=Qualified else 'Wait'. | `=IF(AND(Sales_Data!K2="High",Sales_Data!J2="Qualified"),"Call now","Wait")` | Wait |
| 14 | OR | Lead L001: 'Hot source' if Source is Referral OR Website else 'Other'. | `=IF(OR(Sales_Data!I2="Referral",Sales_Data!I2="Website"),"Hot source","Other")` | Hot source |
| 15 | IFERROR | Days since last contact for L001 as of 01-Dec-2026; show 'Not contacted' if blank. | `=IFERROR(DATE(2026,12,1)-Sales_Data!L2,"Not contacted")` | 6 |
| 16 | VLOOKUP | Company name for Lead ID L050. | `=VLOOKUP("L050",Sales_Data!A2:N201,3,FALSE)` | Vista Learning |
| 17 | XLOOKUP | Status of Lead ID L120. | `=XLOOKUP("L120",Sales_Data!A2:A201,Sales_Data!J2:J201)` | Qualified |
| 18 | INDEX+MATCH | Expected value of Lead ID L075. | `=INDEX(Sales_Data!N2:N201,MATCH("L075",Sales_Data!A2:A201,0))` | 98000 |
| 19 | LEFT | First 5 digits of the phone number of L001. | `=LEFT(Sales_Data!G2,5)` | 90000 |
| 20 | RIGHT | Last 4 digits of the phone number of L001. | `=RIGHT(Sales_Data!G2,4)` | 4954 |
| 21 | MID | Characters 6-8 of phone of L001. | `=MID(Sales_Data!G2,6,3)` | 449 |
| 22 | LEN | Length of the email address of L001. | `=LEN(Sales_Data!H2)` | 42 |
| 23 | TRIM | TRIM the text '  Neha   Rao  '. | `=TRIM("  Neha   Rao  ")` | Neha Rao |
| 24 | CONCAT | Join name and company of L001 as 'Name - Company'. | `=CONCAT(Sales_Data!B2," - ",Sales_Data!C2)` | Sanjay Menon - Surya Technologies |
| 25 | TEXTJOIN | Join the cities of the first 4 leads with ', '. | `=TEXTJOIN(", ",TRUE,Sales_Data!E2:E5)` | Mumbai, Hyderabad, Bengaluru, Surat |
| 26 | FIND | Position of '@' in the email of L001. | `=FIND("@",Sales_Data!H2)` | 13 |
| 27 | SEARCH | Position of 'example' (case-insensitive) in the email of L001. | `=SEARCH("EXAMPLE",Sales_Data!H2)` | 32 |
| 28 | MID+FIND | Extract the domain (text after @) of L001's email. | `=MID(Sales_Data!H2,FIND("@",Sales_Data!H2)+1,100)` | suryatechnologies.example.com |
| 29 | DATE | Create the date 15-Dec-2026 and subtract 01-Dec-2026 (number of days). | `=DATE(2026,12,15)-DATE(2026,12,1)` | 14 |
| 30 | EOMONTH | End of the month of 01-Dec-2026 (format as date). | `=EOMONTH(DATE(2026,12,1),0)` | 31-Dec-2026 (serial 46387) |
| 31 | DATEDIF | Complete months between 15-Jan-2026 and 01-Dec-2026. | `=DATEDIF(DATE(2026,1,15),DATE(2026,12,1),"m")` | 10 |
| 32 | ROUND | Round 1/7 of L001's expected value to 0 decimals. | `=ROUND(Sales_Data!N2/7,0)` | 34071 |
| 33 | ROUNDUP | Round that 1/7 value up to the nearest hundred. | `=ROUNDUP(Sales_Data!N2/7,-2)` | 34100.0 |
| 34 | ROUNDDOWN | Round that 1/7 value down to the nearest hundred. | `=ROUNDDOWN(Sales_Data!N2/7,-2)` | 34000 |
| 35 | Conversion rate | Lead-to-customer conversion % (Won ÷ total) as a number like 0.045. | `=COUNTIF(Sales_Data!J2:J201,"Won")/COUNTA(Sales_Data!A2:A201)` | 0.08 |
| 36 | Top source | How many leads came from LinkedIn? (then find the top source with a pivot table) | `=COUNTIF(Sales_Data!I2:I201,"LinkedIn")` | 27 |

Notes: (1) Excel 365/2021 is needed for XLOOKUP, IFS, TEXTJOIN and CONCAT; in older versions use VLOOKUP, nested IF and `&`. (2) Format task 30 as a date. (3) Messy_Data cleaning steps: `=PROPER(TRIM(A2))`, Remove Duplicates (5 exact duplicate rows were added), Text to Columns on comma, `=RIGHT(SUBSTITUTE(D2,,),10)`, `=LOWER(E2)`.
