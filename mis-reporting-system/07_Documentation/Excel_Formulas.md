# Exact Excel formulas used

Copied from the workbook. Named ranges such as `s_Revenue` are listed under Formulas > Name Manager.

## Raw_Data!L2: Flags a repeated transaction ID

```excel
=IF(COUNTIF($A$2:A2,A2)>1,"Duplicate","")
```

## Raw_Data!N2: Nested IF that gives each raw row an audit status

```excel
=IF(L2="Duplicate","Remove: duplicate",IF(G2="","Reject: no quantity",IF(G2<=0,"Reject: bad quantity",IF(ISNA(MATCH(TRIM(C2),Employees!$A$2:$A$31,0)),"Reject: unknown employee",IF(AND(ISNUMBER(B2),OR(B2<DATE(2025,4,1),B2>DATE(2026,3,31))),"Reject: date outside FY",IF(M2>0,"Fix: missing value",IF(OR(ISTEXT(B2),NOT(EXACT(C2,UPPER(TRIM(C2)))),NOT(EXACT(F2,TRIM(F2)))),"Fix: format","OK")))))))
```

## Cleaned_Data!K2: XLOOKUP: employee name from employee ID

```excel
=XLOOKUP(C2,Employees!$A$2:$A$31,Employees!$B$2:$B$31,"Not found")
```

## Cleaned_Data!L2: VLOOKUP: department ID

```excel
=VLOOKUP(C2,Employees!$A$2:$D$31,4,FALSE)
```

## Cleaned_Data!M2: INDEX and MATCH: department name

```excel
=INDEX(Departments!$B$2:$B$9,MATCH(L2,Departments!$A$2:$A$9,0))
```

## Cleaned_Data!R2: Revenue after discount

```excel
=G2*H2*(100-I2)/100
```

## Cleaned_Data!U2: Date function: first day of the month

```excel
=DATE(YEAR(B2),MONTH(B2),1)
```

## Cleaned_Data!V2: Date function: Monday of the week

```excel
=B2-WEEKDAY(B2,2)+1
```

## Daily_Sales!C10: COUNTIFS: transactions on a date

```excel
=COUNTIFS(s_Date,A10)
```

## Daily_Sales!E10: SUMIFS: revenue on a date

```excel
=SUMIFS(s_Revenue,s_Date,A10)
```

## Daily_Sales!F10: IFERROR: avoids divide-by-zero

```excel
=IFERROR(E10/C10,0)
```

## Monthly_Sales!E6: Month-on-month growth

```excel
=IFERROR((D6-D5)/D5,"N/A")
```

## Monthly_Sales!C21: SUMIFS with two conditions (product and month)

```excel
=SUMIFS(s_Revenue,s_Prod,$A21,s_Month,C$20)
```

## Employee_Performance!I5: Achievement %

```excel
=IFERROR(G5/H5,0)
```

## Employee_Performance!O5: RANK by achievement

```excel
=RANK(I5,$I$5:$I$26)
```

## Employee_Performance!P5: Nested IF: performance category

```excel
=IF(I5>=1.1,"Top Performer",IF(I5>=0.95,"On Target",IF(I5>=0.8,"Needs Improvement","Underperformer")))
```

## Target_vs_Achievement!F5: Nested IF: target status

```excel
=IF(D5>=1,"Achieved",IF(D5>=0.9,"Near Target","Below Target"))
```

## Profit_and_Loss!B9: Expense of one category in one month

```excel
=SUMIFS(x_Amount,x_Category,$A9,x_Month,B$4)
```

## Management_Summary!B7: XLOOKUP of the selected month

```excel
=XLOOKUP($B$4,Monthly_Sales!$A$5:$A$16,Monthly_Sales!$D$5:$D$16,0)
```

## Management_Summary!B15: INDEX and MATCH across columns

```excel
=INDEX(Profit_and_Loss!$B$7:$M$7,MATCH($B$4,Profit_and_Loss!$B$4:$M$4,0))
```

## Management_Summary!B22: Name of the best month

```excel
=INDEX(Monthly_Sales!$A$5:$A$16,MATCH(C22,Monthly_Sales!$D$5:$D$16,0))
```

