# 📐 Excel Formula Cheat Sheet
## Excel Practical Assignment — All 12 Sections

---

## Section 1: Basic Arithmetic Operations

| Formula | Syntax | Example | What it does |
|---------|--------|---------|--------------|
| SUM | `=SUM(range)` | `=SUM(B4:B15)` | Total of all values |
| MAX | `=MAX(range)` | `=MAX(B4:B15)` | Highest value |
| MIN | `=MIN(range)` | `=MIN(B4:B15)` | Lowest value |
| SMALL | `=SMALL(range,k)` | `=SMALL(B4:B15,2)` | k-th smallest value |
| LARGE | `=LARGE(range,k)` | `=LARGE(B4:B15,3)` | k-th largest value |
| MEDIAN | `=MEDIAN(range)` | `=MEDIAN(B4:B15)` | Middle value |
| AVERAGE | `=AVERAGE(range)` | `=AVERAGE(B4:B15)` | Mean value |
| TRANSPOSE | `=TRANSPOSE(range)` | `=TRANSPOSE(B4:B15)` | Flip rows↔columns |
| POWER (CAGR) | `=POWER(end/start,1/(n-1))-1` | `=POWER(B8/B4,1/4)-1` | Compound growth rate |
| YoY Growth | `=(current-previous)/previous` | `=(B5-B4)/B4` | Year-over-year % change |

---

## Section 2: Formatting

| Feature | How to Apply |
|---------|-------------|
| Currency Format | Select cells → Ctrl+1 → Number → Currency |
| Custom Thousands | Format: `#,##0.0,"K"` |
| Percentage | Format: `0.00%` |
| Red Negatives | Format: `#,##0.00;[Red]-#,##0.00` |
| Scientific | Format: `0.00E+00` |
| Conditional Format | Home → Conditional Formatting → New Rule |
| Wrap Text | Home → Wrap Text (or Alt+H+W) |
| Merge & Center | Home → Merge & Center |
| Format Painter | Home → Format Painter (paintbrush icon) |
| Text Rotation | Format Cells → Alignment → Orientation |

---

## Section 3: Sort & Filter

| Task | Steps |
|------|-------|
| Sort Ascending | Data → Sort → Column → A to Z / Smallest to Largest |
| Sort Descending | Data → Sort → Column → Z to A / Largest to Smallest |
| Sort by Color | Data → Sort → Sort On = Cell Color |
| Multi-level Sort | Data → Sort → Add Level → set primary + secondary |
| Filter | Data → Filter → click dropdown on column header |
| Custom Sort | Data → Sort → Order → Custom List |

---

## Section 4: Date Formulas

| Formula | Syntax | Example | Result |
|---------|--------|---------|--------|
| TODAY | `=TODAY()` | `=TODAY()` | Current date |
| DATE | `=DATE(y,m,d)` | `=DATE(2024,12,25)` | Dec 25, 2024 |
| YEAR | `=YEAR(date)` | `=YEAR(B2)` | 2017 |
| MONTH | `=MONTH(date)` | `=MONTH(B2)` | 11 |
| DAY | `=DAY(date)` | `=DAY(B2)` | 8 |
| Duration | `=end_date - start_date` | `=C2-B2` | Days between |
| DATEDIF (Days) | `=DATEDIF(start,end,"D")` | `=DATEDIF(B2,C2,"D")` | Exact days |
| DATEDIF (Months) | `=DATEDIF(start,end,"M")` | `=DATEDIF(B2,C2,"M")` | Exact months |
| DATEDIF (Years) | `=DATEDIF(start,end,"Y")` | `=DATEDIF(B2,C2,"Y")` | Exact years |
| NETWORKDAYS | `=NETWORKDAYS(start,end)` | `=NETWORKDAYS(B2,C2)` | Working days only |
| EOMONTH | `=EOMONTH(date,0)` | `=EOMONTH(B2,0)` | Last day of month |

---

## Section 5: Logical Functions

| Formula | Syntax | Example | Notes |
|---------|--------|---------|-------|
| IF | `=IF(condition, true, false)` | `=IF(D2>500,"High","Low")` | Basic condition |
| AND | `=AND(cond1, cond2)` | `=AND(D2>200,E2>0)` | All must be TRUE |
| OR | `=OR(cond1, cond2)` | `=OR(D2>500,C2="Technology")` | Any can be TRUE |
| Nested IF | `=IF(c1,v1,IF(c2,v2,v3))` | `=IF(D2>1000,"A",IF(D2>500,"B","C"))` | Multiple conditions |
| IF + AND | `=IF(AND(c1,c2),true,false)` | `=IF(AND(C2="Technology",D2>1000),"High Value","Standard")` | Combined |
| IF + OR | `=IF(OR(c1,c2),true,false)` | `=IF(OR(D2>500,C2="Tech"),"Flag","OK")` | Either condition |
| IFERROR | `=IFERROR(formula, fallback)` | `=IFERROR(D2/F2,"No Discount")` | Handles errors |

---

## Section 6: Data Cleaning

### Text Functions

| Formula | Syntax | Example | Output |
|---------|--------|---------|--------|
| UPPER | `=UPPER(text)` | `=UPPER("hello")` | HELLO |
| LOWER | `=LOWER(text)` | `=LOWER("HELLO")` | hello |
| PROPER | `=PROPER(text)` | `=PROPER("hello world")` | Hello World |
| TRIM | `=TRIM(text)` | `=TRIM("  hello  ")` | hello |
| LEN | `=LEN(text)` | `=LEN("hello")` | 5 |
| LEFT | `=LEFT(text,n)` | `=LEFT("Excel",3)` | Exc |
| RIGHT | `=RIGHT(text,n)` | `=RIGHT("Excel",3)` | cel |
| MID | `=MID(text,start,len)` | `=MID("Excel",2,3)` | xce |
| VALUE | `=VALUE(text)` | `=VALUE("123")` | 123 (number) |
| CONCATENATE | `=CONCATENATE(t1,t2)` | `=CONCATENATE(A2," ",B2)` | First Last |
| Ampersand | `=t1&t2` | `=A2&" "&B2` | First Last |

### SEARCH vs FIND

| | SEARCH | FIND |
|--|--------|------|
| Case sensitive | ❌ No | ✅ Yes |
| Wildcards | ✅ Yes | ❌ No |
| Syntax | `=SEARCH("find",text)` | `=FIND("Find",text)` |
| Returns | Position number | Position number |
| Error if not found | #VALUE! | #VALUE! |

### Combined: SEARCH + MID
```excel
=MID(A2, SEARCH("@",A2)+1, LEN(A2))   → Extract domain from email
=MID(A2, SEARCH(" ",A2)+1, 100)        → Extract last name
```

---

## Section 7: Pivot Tables

| Task | Steps |
|------|-------|
| Create Pivot | Select data → Insert → PivotTable |
| Group by Month | Right-click date field → Group → select Months |
| Group by Quarter | Right-click date field → Group → select Quarters |
| Custom Group | Select items → right-click → Group |
| Handle Blanks | PivotTable Options → Layout → "For empty cells show: 0" |
| Conditional Format | Select values → Home → Conditional Formatting |
| Refresh Pivot | Right-click pivot → Refresh |

---

## Section 8: LOOKUP Formulas

### VLOOKUP
```excel
=VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])

Exact match:       =VLOOKUP(A2, $D$2:$G$100, 3, FALSE)
Approx match:      =VLOOKUP(A2, $D$2:$G$100, 3, TRUE)
With error handle: =IFERROR(VLOOKUP(A2,$D$2:$G$100,3,FALSE),"Not Found")
Named range:       =VLOOKUP(A2, ProductTable, 3, FALSE)
```

### HLOOKUP
```excel
=HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])

Example: =HLOOKUP("Technology", B1:D4, 2, FALSE)
```

### VLOOKUP vs HLOOKUP

| | VLOOKUP | HLOOKUP |
|--|---------|---------|
| Direction | Vertical (columns) | Horizontal (rows) |
| Lookup in | First column | First row |
| Use when | Data in rows | Data in columns |

---

## Section 9: Conditional Aggregation

### Single Criteria
```excel
=COUNTIF(range, criteria)
  Example: =COUNTIF(C:C,"Technology")         → Count Technology orders

=SUMIF(criteria_range, criteria, sum_range)
  Example: =SUMIF(C:C,"Technology",F:F)       → Sum Technology sales

=AVERAGEIF(criteria_range, criteria, avg_range)
  Example: =AVERAGEIF(D:D,"West",F:F)         → Avg West region sales
```

### Multiple Criteria
```excel
=COUNTIFS(range1, criteria1, range2, criteria2, ...)
  Example: =COUNTIFS(C:C,"Technology",D:D,"West")

=SUMIFS(sum_range, range1, criteria1, range2, criteria2, ...)
  Example: =SUMIFS(F:F, C:C,"Furniture", D:D,"West")
```

### Superstore Specific Examples
```excel
Total Furniture sales in West:
=SUMIFS(Sales_col, Category_col,"Furniture", Region_col,"West")

Count profitable Technology orders:
=COUNTIFS(Category_col,"Technology", Profit_col,">0")

Average discount for Office Supplies:
=AVERAGEIF(Category_col,"Office Supplies", Discount_col)
```

---

## Section 10: Conditional Formatting

| Type | How to Apply |
|------|-------------|
| Highlight cells | Home → CF → Highlight Cells Rules |
| Top/Bottom rules | Home → CF → Top/Bottom Rules |
| Color Scale | Home → CF → Color Scales |
| Data Bars | Home → CF → Data Bars |
| Icon Sets | Home → CF → Icon Sets |
| New Rule | Home → CF → New Rule → Formula-based |

**Formula-based CF example:**
```excel
=D2>AVERAGE($D$2:$D$100)    → highlight above-average sales
```

---

## Section 11: Report Consolidation

### SUBTOTAL Function Codes

| Code | Function |
|------|----------|
| 1 | AVERAGE |
| 2 | COUNT |
| 3 | COUNTA |
| 4 | MAX |
| 5 | MIN |
| 9 | SUM |
| 101–109 | Same but ignores manually hidden rows |

```excel
=SUBTOTAL(9, B2:B100)    → SUM (ignores filtered rows)
=SUBTOTAL(1, B2:B100)    → AVERAGE
=SUBTOTAL(2, B2:B100)    → COUNT
```

### Cross-sheet Reference
```excel
=SUM(Sheet1:Sheet4!B7)              → Sum B7 across Sheet1 to Sheet4
=S11_Q1!B7                          → Reference cell from another sheet
```

---

## Section 12: VBA Macros

### Basic VBA Structure
```vba
Sub MacroName()
    ' Your code here
    Range("A1").Value = "Hello"
    MsgBox "Done!"
End Sub
```

### Format Table Macro
```vba
Sub FormatTable()
    Range("A1:F1").Interior.Color = RGB(31, 78, 121)
    Range("A1:F1").Font.Color = RGB(255, 255, 255)
    Range("A1:F1").Font.Bold = True
    MsgBox "Table formatted successfully!"
End Sub
```

### Auto-run on Open
```vba
Private Sub Workbook_Open()
    MsgBox "Welcome to Excel Assignment!"
End Sub
```

### How to Enable Developer Tab
```
File → Options → Customize Ribbon → Check "Developer" → OK
```

### Keyboard Shortcuts
| Action | Shortcut |
|--------|----------|
| Open VBA Editor | Alt + F11 |
| Run Macro | F5 |
| Record Macro | Developer → Record Macro |
| Stop Recording | Developer → Stop Recording |

---

*Cheat Sheet — Excel Practical Assignment Portfolio*
