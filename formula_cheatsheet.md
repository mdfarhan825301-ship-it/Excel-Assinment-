# 📘 Excel Formula Cheatsheet
### Hospital Administration Dataset — Complete Formula Reference

> All formulas reference the hospital dataset columns:
> `A=Patient_ID | B=Patient_Name | C=Age | D=Gender | E=Blood_Group | F=Department | G=Doctor_Name | H=Diagnosis | I=Admission_Date | J=Discharge_Date | K=Length_of_Stay | L=Admission_Type | M=Ward_Type | N=Insurance_Type | O=Daily_Rate | P=Medicine_Cost | Q=Lab_Cost | R=Procedure_Cost | S=Total_Bill | T=Discharge_Status`

---

## Section 1 — Basic Formulas

### SUM
| Item | Detail |
|---|---|
| **Purpose** | Add all values in a range |
| **Syntax** | `=SUM(number1, [number2], ...)` |
| **Example** | `=SUM(S2:S501)` |
| **Output** | Total of all patient bills |
| **Business Use Case** | Monthly or yearly total hospital revenue |
| **Common Errors** | `#VALUE!` if text cells are included in range |
| **Tips** | Use `Alt + =` shortcut to auto-insert SUM for selected range |

### MAX
| Item | Detail |
|---|---|
| **Purpose** | Return the largest value in a range |
| **Syntax** | `=MAX(number1, [number2], ...)` |
| **Example** | `=MAX(S2:S501)` |
| **Output** | Highest single patient bill |
| **Business Use Case** | Identify most expensive treatment episode for cost review |
| **Common Errors** | Returns 0 if range contains only text |
| **Tips** | Combine with MATCH to find the patient ID of the max bill |

### MIN
| Item | Detail |
|---|---|
| **Purpose** | Return the smallest value in a range |
| **Syntax** | `=MIN(number1, [number2], ...)` |
| **Example** | `=MIN(S2:S501)` |
| **Output** | Lowest patient bill |
| **Business Use Case** | Baseline billing check; identify anomalously low bills |
| **Common Errors** | Ignores text and blank cells silently |
| **Tips** | Use `=MINIFS()` to find minimum with conditions |

### MEDIAN
| Item | Detail |
|---|---|
| **Purpose** | Return the middle value of a sorted dataset |
| **Syntax** | `=MEDIAN(number1, [number2], ...)` |
| **Example** | `=MEDIAN(S2:S501)` |
| **Output** | Median total bill across 500 patients |
| **Business Use Case** | Better than AVERAGE for skewed billing data — resists outliers |
| **Common Errors** | None common; but often confused with AVERAGE |
| **Tips** | If MEDIAN >> AVERAGE, data is right-skewed (a few very high bills pulling average up) |

### AVERAGE
| Item | Detail |
|---|---|
| **Purpose** | Arithmetic mean of a range |
| **Syntax** | `=AVERAGE(number1, [number2], ...)` |
| **Example** | `=AVERAGE(K2:K501)` |
| **Output** | Average length of stay (days) |
| **Business Use Case** | Benchmark LOS against national averages |
| **Common Errors** | Skewed by outliers; prefer MEDIAN for non-normal distributions |
| **Tips** | Use AVERAGEIF to average only one department's LOS |

### SMALL
| Item | Detail |
|---|---|
| **Purpose** | Return the Nth smallest value |
| **Syntax** | `=SMALL(array, k)` |
| **Example** | `=SMALL(S2:S501, 5)` |
| **Output** | 5th lowest bill amount |
| **Business Use Case** | Identify bottom-tier billing cases for pricing review |
| **Common Errors** | `#NUM!` if k > number of values in range |
| **Tips** | Use in tables: `=SMALL($S$2:$S$501, ROW()-1)` to auto-rank |

### LARGE
| Item | Detail |
|---|---|
| **Purpose** | Return the Nth largest value |
| **Syntax** | `=LARGE(array, k)` |
| **Example** | `=LARGE(S2:S501, 5)` |
| **Output** | 5th highest bill amount |
| **Business Use Case** | Identify top 5 most expensive patients for case management |
| **Common Errors** | `#NUM!` if k exceeds array size |
| **Tips** | Combine with INDEX+MATCH to retrieve associated patient names |

### COUNT
| Item | Detail |
|---|---|
| **Purpose** | Count cells containing numbers |
| **Syntax** | `=COUNT(value1, [value2], ...)` |
| **Example** | `=COUNT(C2:C501)` |
| **Output** | Number of patients with numeric ages recorded |
| **Business Use Case** | Verify completeness of numeric data fields |
| **Common Errors** | Skips text and blank cells — use COUNTA for mixed data |
| **Tips** | `COUNT` vs `COUNTA`: COUNT=numbers only, COUNTA=any non-blank |

### COUNTA
| Item | Detail |
|---|---|
| **Purpose** | Count all non-empty cells |
| **Syntax** | `=COUNTA(value1, [value2], ...)` |
| **Example** | `=COUNTA(A2:A501)` |
| **Output** | Total patient records entered |
| **Business Use Case** | Data completeness audit for any column |
| **Common Errors** | Counts cells with spaces as non-empty — use TRIM first |
| **Tips** | `=ROWS(A2:A501)-COUNTBLANK(A2:A501)` is equivalent |

### COUNTBLANK
| Item | Detail |
|---|---|
| **Purpose** | Count empty cells in a range |
| **Syntax** | `=COUNTBLANK(range)` |
| **Example** | `=COUNTBLANK(O2:O501)` |
| **Output** | Number of missing Daily_Rate values |
| **Business Use Case** | Data quality dashboard — flag incomplete records |
| **Common Errors** | Cells with `=""` formulas are counted as blank |
| **Tips** | `=COUNTA(O:O)-1 + COUNTBLANK(O2:O501)` gives full picture |

### POWER (CAGR)
| Item | Detail |
|---|---|
| **Purpose** | Compound Annual Growth Rate calculation |
| **Syntax** | `=POWER(end_value/start_value, 1/years) - 1` |
| **Example** | `=POWER(S501/S2, 1/2) - 1` |
| **Output** | 2-year CAGR of patient billing |
| **Business Use Case** | Multi-year revenue growth benchmarking for hospital management |
| **Common Errors** | `#DIV/0!` if start value is 0; `#NUM!` if negative base with fractional exponent |
| **Tips** | Format result as percentage: `0.00%` |

---

## Section 2 — Formatting

### Custom Number Formats
| Format Code | Display Example | Use Case |
|---|---|---|
| `₹#,##0.00` | ₹1,78,010.00 | Indian rupee billing |
| `$#,##0.00` | $178,010.00 | USD reporting |
| `0.00%` | 15.32% | Recovery rates, growth |
| `#,##0` | 1,78,010 | Revenue, costs |
| `DD-MMM-YYYY` | 14-Mar-2023 | Clinical date display |
| `#,##0;(#,##0)` | (5,000) | Budget variances |
| `#,##0;-#,##0;"-"` | – | Suppress zeros |
| `#,##0,"K"` | 125K | Dashboard KPIs |

---

## Section 3 — Sorting and Filtering

> No formulas — refer to worksheet `03_Sort_Filter` for step-by-step instructions.
> Key tip: always convert data to an Excel Table (Ctrl+T) before sorting and filtering for best results.

---

## Section 4 — Date Functions

### TODAY
| Item | Detail |
|---|---|
| **Purpose** | Returns the current system date |
| **Syntax** | `=TODAY()` |
| **Example** | `=TODAY()` |
| **Output** | Current date (recalculates on file open) |
| **Business Use Case** | Calculate how long ago a patient was admitted |
| **Common Errors** | Date displays as a number → format cell as Date |
| **Tips** | Use `=NOW()` for current date + time |

### DATEDIF
| Item | Detail |
|---|---|
| **Purpose** | Calculate exact difference between two dates |
| **Syntax** | `=DATEDIF(start_date, end_date, unit)` |
| **Example** | `=DATEDIF(I2, J2, "D")` |
| **Output** | Length of stay in days |
| **Business Use Case** | Verify LOS column; calculate patient age from DOB |
| **Common Errors** | Not in function wizard — must type manually. `"Y"=years, "M"=months, "D"=days` |
| **Tips** | For age: `=DATEDIF(DOB_cell, TODAY(), "Y")` |

### NETWORKDAYS
| Item | Detail |
|---|---|
| **Purpose** | Count working days between two dates (excludes weekends) |
| **Syntax** | `=NETWORKDAYS(start_date, end_date, [holidays])` |
| **Example** | `=NETWORKDAYS(I2, J2)` |
| **Output** | Billable working days for a patient stay |
| **Business Use Case** | Calculate billing days excluding weekends and public holidays |
| **Common Errors** | Includes both start and end dates by default |
| **Tips** | Pass a holidays range as third argument to exclude public holidays |

### DATE
| Item | Detail |
|---|---|
| **Purpose** | Construct a date from year, month, day components |
| **Syntax** | `=DATE(year, month, day)` |
| **Example** | `=DATE(YEAR(I2), MONTH(I2), 1)` |
| **Output** | First day of the admission month |
| **Business Use Case** | Standardise dates; create month-start anchors for grouping |
| **Common Errors** | `#VALUE!` if arguments are not integers |
| **Tips** | Combine with SUMIFS for month-based aggregations |

### EDATE
| Item | Detail |
|---|---|
| **Purpose** | Add or subtract a number of months from a date |
| **Syntax** | `=EDATE(start_date, months)` |
| **Example** | `=EDATE(I2, 3)` |
| **Output** | Follow-up date 3 months after admission |
| **Business Use Case** | Schedule next review appointment |
| **Common Errors** | Output is a serial number — format as date |
| **Tips** | Negative months go backward: `=EDATE(TODAY(), -6)` = 6 months ago |

### EOMONTH
| Item | Detail |
|---|---|
| **Purpose** | Return the last day of the month N months away |
| **Syntax** | `=EOMONTH(start_date, months)` |
| **Example** | `=EOMONTH(I2, 0)` |
| **Output** | Last day of the admission month |
| **Business Use Case** | Month-end billing cutoff; financial period boundaries |
| **Common Errors** | `months=0` = same month end; `months=-1` = previous month end |
| **Tips** | `=EOMONTH(TODAY(),0)+1` = first day of next month |

---

## Section 5 — Logical Functions

### IF
| Item | Detail |
|---|---|
| **Purpose** | Return one value if condition is TRUE, another if FALSE |
| **Syntax** | `=IF(logical_test, value_if_true, value_if_false)` |
| **Example** | `=IF(S2>100000,"High Cost","Normal")` |
| **Output** | "High Cost" or "Normal" |
| **Business Use Case** | Flag patients for case management review |
| **Common Errors** | Forgetting `value_if_false` returns FALSE (boolean) |
| **Tips** | Nest up to 64 IFs, but prefer IFS() for 4+ conditions |

### AND
| Item | Detail |
|---|---|
| **Purpose** | TRUE only if ALL conditions are met |
| **Syntax** | `=AND(logical1, logical2, ...)` |
| **Example** | `=IF(AND(S2>50000, N2="Self-pay"), "Review", "OK")` |
| **Output** | "Review" or "OK" |
| **Business Use Case** | Insurance review queue: high bill AND uninsured |
| **Common Errors** | Returns TRUE/FALSE alone — usually used inside IF |
| **Tips** | All conditions must be true: `AND(A>0, B>0, C>0)` |

### OR
| Item | Detail |
|---|---|
| **Purpose** | TRUE if AT LEAST ONE condition is met |
| **Syntax** | `=OR(logical1, logical2, ...)` |
| **Example** | `=IF(OR(L2="Emergency", H2="Stroke"), "Critical", "Routine")` |
| **Output** | "Critical" or "Routine" |
| **Business Use Case** | Priority flagging for any critical pathway trigger |
| **Common Errors** | Confusing with AND; OR needs only one true condition |
| **Tips** | Combine AND + OR for complex rules: `=IF(AND(OR(...), ...), ...)` |

### IFERROR
| Item | Detail |
|---|---|
| **Purpose** | Return a custom value if formula produces any error |
| **Syntax** | `=IFERROR(value, value_if_error)` |
| **Example** | `=IFERROR(VLOOKUP(A2,Data!A:T,19,0),"Not Found")` |
| **Output** | Bill amount or "Not Found" |
| **Business Use Case** | Suppress #N/A in lookup formulas for clean reports |
| **Common Errors** | Masks legitimate errors — use only after formula is verified |
| **Tips** | Prefer `IFERROR` over `ISERROR` for cleaner syntax |

### IFS
| Item | Detail |
|---|---|
| **Purpose** | Check multiple conditions, return value for first TRUE |
| **Syntax** | `=IFS(cond1, val1, cond2, val2, ..., TRUE, default)` |
| **Example** | `=IFS(C2<18,"Pediatric", C2<40,"Adult", C2<65,"Middle-Aged", TRUE,"Senior")` |
| **Output** | Age group category |
| **Business Use Case** | Patient demographic segmentation for care planning |
| **Common Errors** | Must end with `TRUE, default` or get `#N/A` if no condition matches |
| **Tips** | Excel 2019+ / Office 365 only. Use nested IF for earlier versions |

---

## Section 6 — Text Functions

### TRIM
| Item | Detail |
|---|---|
| **Purpose** | Remove leading, trailing, and excess internal spaces |
| **Syntax** | `=TRIM(text)` |
| **Example** | `=TRIM("  Dr. Sharma  ")` |
| **Output** | "Dr. Sharma" |
| **Business Use Case** | Clean imported patient names before deduplication |
| **Common Errors** | Does not remove non-breaking spaces (CHAR(160)) — use SUBSTITUTE |
| **Tips** | `=TRIM(SUBSTITUTE(A2,CHAR(160)," "))` handles both space types |

### LEFT / RIGHT / MID
| Item | Detail |
|---|---|
| **Purpose** | Extract characters from start, end, or middle of text |
| **Syntax** | `=LEFT(text, num_chars)` / `=RIGHT(text, num_chars)` / `=MID(text, start, num_chars)` |
| **Example** | `=LEFT("PID0001",3)` → "PID" |
| **Output** | Text substring |
| **Business Use Case** | Parse Patient_ID components; extract department codes |
| **Common Errors** | MID `start_num` is 1-indexed; error if start > LEN(text) |
| **Tips** | Combine with FIND to extract variable-length substrings dynamically |

### FIND vs SEARCH
| Feature | FIND | SEARCH |
|---|---|---|
| Case Sensitive | ✅ YES | ❌ NO |
| Wildcards | ❌ No | ✅ Yes (* and ?) |
| Example | `=FIND("sharma","Dr. Sharma")` → `#VALUE!` | `=SEARCH("sharma","Dr. Sharma")` → `5` |
| Use Case | Exact string matching | Flexible pattern matching |

### TEXTJOIN
| Item | Detail |
|---|---|
| **Purpose** | Join multiple text values with a delimiter |
| **Syntax** | `=TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)` |
| **Example** | `=TEXTJOIN(", ", TRUE, H2:H5)` |
| **Output** | "Hypertension, Fracture, Stroke, Cancer" |
| **Business Use Case** | Create comma-separated diagnosis lists for discharge summaries |
| **Common Errors** | Excel 2019+ only; earlier versions: use CONCATENATE with & |
| **Tips** | Set `ignore_empty=TRUE` to skip blank cells in range |

### SUBSTITUTE
| Item | Detail |
|---|---|
| **Purpose** | Replace specific text within a string |
| **Syntax** | `=SUBSTITUTE(text, old_text, new_text, [instance_num])` |
| **Example** | `=SUBSTITUTE(G2,"Dr. ","Doctor ")` |
| **Output** | "Doctor Sharma" |
| **Business Use Case** | Bulk standardise doctor title formatting |
| **Common Errors** | Case-sensitive; "dr." won't match "Dr." |
| **Tips** | 4th argument controls which occurrence: `=SUBSTITUTE(A2,"-","",2)` removes 2nd hyphen only |

---

## Section 7 — Pivot Tables

### GETPIVOTDATA
| Item | Detail |
|---|---|
| **Purpose** | Extract a specific value from a Pivot Table |
| **Syntax** | `=GETPIVOTDATA("data_field", pivot_table_ref, [field1, item1], ...)` |
| **Example** | `=GETPIVOTDATA("Total_Bill",A3,"Department","Cardiology")` |
| **Output** | Cardiology total revenue from pivot |
| **Business Use Case** | Reference pivot results in summary dashboards dynamically |
| **Common Errors** | Reference breaks if pivot layout changes |
| **Tips** | Disable auto-GETPIVOTDATA: File → Options → Formulas → uncheck "Use GetPivotData" |

---

## Section 8 — Lookup Functions

### VLOOKUP
| Item | Detail |
|---|---|
| **Purpose** | Look up a value in the first column of a range and return a value from a specified column |
| **Syntax** | `=VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])` |
| **Example** | `=VLOOKUP("PID0001", Data!A:T, 19, FALSE)` |
| **Output** | Total_Bill for PID0001 |
| **Business Use Case** | Retrieve any patient field by Patient_ID |
| **Common Errors** | `#N/A` if lookup_value not found; col_index_num > table width → `#REF!` |
| **Tips** | Lookup column MUST be the leftmost column of the range |

### INDEX + MATCH
| Item | Detail |
|---|---|
| **Purpose** | Flexible two-way lookup — no leftmost-column restriction |
| **Syntax** | `=INDEX(return_range, MATCH(lookup_value, lookup_range, 0))` |
| **Example** | `=INDEX(Data!G:G, MATCH("PID0003", Data!A:A, 0))` |
| **Output** | Doctor_Name for PID0003 |
| **Business Use Case** | Lookup in any direction; reference columns left of lookup column |
| **Common Errors** | `#N/A` if MATCH fails; ensure 0 (exact match) in MATCH |
| **Tips** | Preferred over VLOOKUP in professional models — more robust to column insertions |

### XLOOKUP
| Item | Detail |
|---|---|
| **Purpose** | Modern replacement for VLOOKUP/HLOOKUP — searches any direction |
| **Syntax** | `=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])` |
| **Example** | `=XLOOKUP("PID0001", Data!A:A, Data!S:S, "Not Found")` |
| **Output** | Total_Bill for PID0001 |
| **Business Use Case** | Any patient data retrieval with built-in error handling |
| **Common Errors** | Excel 365 / Excel 2021+ only — not in older versions |
| **Tips** | No need for IFERROR wrapper — use the `if_not_found` argument directly |

---

## Section 9 — Conditional Aggregations

### COUNTIF
| Item | Detail |
|---|---|
| **Purpose** | Count cells matching a single criterion |
| **Syntax** | `=COUNTIF(range, criteria)` |
| **Example** | `=COUNTIF(Data!F:F, "Cardiology")` |
| **Output** | Number of Cardiology patients |
| **Business Use Case** | Admissions count by department, diagnosis, or doctor |
| **Common Errors** | Criteria must be in quotes for text: `"Cardiology"` not `Cardiology` |
| **Tips** | Wildcards: `=COUNTIF(G:G,"Dr.*")` counts all Dr. entries |

### SUMIFS
| Item | Detail |
|---|---|
| **Purpose** | Sum based on multiple criteria |
| **Syntax** | `=SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)` |
| **Example** | `=SUMIFS(Data!S:S, Data!F:F,"Oncology", Data!M:M,"Private")` |
| **Output** | Total bills for Oncology patients in Private wards |
| **Business Use Case** | Revenue segmentation by department + ward type |
| **Common Errors** | All ranges must be same size; no mixing of single cells and ranges |
| **Tips** | Date criteria: `=SUMIFS(S:S, I:I,">="&DATE(2023,1,1), I:I,"<="&DATE(2023,12,31))` |

### AVERAGEIFS
| Item | Detail |
|---|---|
| **Purpose** | Average based on multiple criteria |
| **Syntax** | `=AVERAGEIFS(average_range, criteria_range1, criteria1, ...)` |
| **Example** | `=AVERAGEIFS(Data!S:S, Data!T:T,"Recovered", Data!D:D,"Female")` |
| **Output** | Average bill for recovered female patients |
| **Business Use Case** | Compare treatment costs by gender and outcome |
| **Common Errors** | Returns `#DIV/0!` if no cells match criteria |
| **Tips** | Wrap in `IFERROR` to handle zero-match scenarios gracefully |

---

## Section 10 — Conditional Formatting

> Conditional Formatting is menu-driven (Home → Conditional Formatting), not formula-based.
> Exception: **Formula Rules** use Excel formulas.

### Formula-Based CF Rules
| Rule | Formula | Applied To | Effect |
|---|---|---|---|
| Long ICU Stay | `=AND($K2>14,$M2="ICU")` | Entire row | Orange fill |
| Senior Patient | `=$C2>65` | Entire row | Light red fill |
| High-Cost Case | `=$S2>150000` | Entire row | Bold red font |
| Deceased Outcome | `=$T2="Deceased"` | Entire row | Dark red fill, white text |
| Data Missing | `=$S2=""` | S column | Yellow fill |

---

## Section 11 — Consolidation

### SUBTOTAL
| Item | Detail |
|---|---|
| **Purpose** | Perform aggregation on visible rows only (respects filters) |
| **Syntax** | `=SUBTOTAL(function_num, ref1, ...)` |
| **Example** | `=SUBTOTAL(9, Data!S2:S501)` |
| **Output** | Sum of visible Total_Bill values after filter applied |
| **Business Use Case** | Dynamic KPI cards that update when user filters data |
| **Common Errors** | Using wrong function number; 100-series (109) vs 1-9 differ in hidden row handling |
| **Tips** | Function 9 = SUM (ignores filtered rows). Function 109 = SUM (ignores filtered AND manually hidden rows) |

| Function # | Operation |
|:---:|---|
| 1 | AVERAGE |
| 2 | COUNT |
| 3 | COUNTA |
| 4 | MAX |
| 5 | MIN |
| 9 | SUM |
| 109 | SUM (ignores manually hidden) |

---

## Section 12 — VBA Reference

> VBA scripts are stored in the `12_VBA_Macros` worksheet.
> Open VBA Editor: `Alt + F11`
> Run macro: `Alt + F8` → select name → Run

### Key VBA Objects for Hospital Data
| Object | Description | Example |
|---|---|---|
| `Workbook` | The Excel file | `ThisWorkbook` |
| `Worksheet` | A single sheet | `ThisWorkbook.Sheets("Data")` |
| `Range` | A cell or range | `ws.Range("A1:T501")` |
| `Cells(r,c)` | Cell by row+col index | `ws.Cells(2,19)` = S2 |
| `Font` | Cell font properties | `ws.Range("A1").Font.Bold = True` |
| `Interior` | Cell background | `ws.Range("A1").Interior.Color = RGB(255,0,0)` |
| `NumberFormat` | Cell number format | `ws.Columns(19).NumberFormat = "#,##0"` |

---

*Last updated: 2024 | Dataset: Hospital Administration Data (Kaggle)*
