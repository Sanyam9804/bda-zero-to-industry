# Excel Formulas Cheat Sheet (BDA)
| Need | Formula |
|---|---|
| Total / average / min / max | `SUM` `AVERAGE` `MIN` `MAX` |
| Count numbers / non-blanks | `COUNT` / `COUNTA` |
| Count by condition | `=COUNTIF(range,"Won")` · `=COUNTIFS(r1,c1,r2,c2)` |
| Sum by condition | `=SUMIF(range,crit,sum)` · `=SUMIFS(sum,r1,c1,r2,c2)` |
| Decide | `=IF(test,yes,no)` · `=IFS(t1,v1,t2,v2,TRUE,v3)` · `AND` `OR` |
| Hide errors | `=IFERROR(x,0)` |
| Lookup | `=VLOOKUP(k,tbl,col,FALSE)` · `=XLOOKUP(k,lk,ret)` · `=INDEX(ret,MATCH(k,lk,0))` |
| Text | `LEFT` `RIGHT` `MID` `LEN` `TRIM` `CONCAT` `TEXTJOIN` `FIND` `SEARCH` `PROPER` `LOWER` |
| Dates | `TODAY()` `NOW()` `DATE(y,m,d)` `EOMONTH(d,0)` `DATEDIF(a,b,"m")` |
| Round | `ROUND(x,0)` `ROUNDUP(x,-2)` `ROUNDDOWN(x,-2)` |
| Ratios | conversion `=won/leads` · achievement `=rev/target` · CAC `=cost/new` |
Shortcuts: Ctrl+T table · Ctrl+Shift+L filter · F4 absolute · Alt+= sum · Ctrl+; date.
