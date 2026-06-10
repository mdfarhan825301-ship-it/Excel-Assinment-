# 📊 Excel Practical Assignment Portfolio

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Status](https://img.shields.io/badge/Status-Complete-brightgreen?style=for-the-badge)
![Sections](https://img.shields.io/badge/Sections-12-blue?style=for-the-badge)
![Formulas](https://img.shields.io/badge/Formulas-301-orange?style=for-the-badge)

> A comprehensive Excel assignment portfolio covering basics to VBA Macros using the **Tableau Sample Superstore Sales** dataset.

---

## 📁 Repository Structure

```
excel-assignment/
├── README.md                   ← You are here
├── data/
│   ├── Sample_Superstore.xlsx  ← Main dataset (9994 rows)
│   └── sample_data.csv         ← Lightweight CSV version
├── solutions/
│   └── Excel_Assignment_Complete.xlsx  ← All 12 sections (16 sheets)
└── docs/
    └── formula_cheatsheet.md   ← Formula reference guide
```

---

## 📦 Dataset

**Source:** [Tableau Sample Superstore Sales](https://community.tableau.com/s/question/0D54T00000CWeX8SAL/sample-superstore-sales-excelxls)

| Column | Type | Description |
|--------|------|-------------|
| Order ID | Text | Unique order identifier |
| Order Date | Date | Date order was placed |
| Ship Date | Date | Date order was shipped |
| Category | Text | Furniture / Office Supplies / Technology |
| Sub-Category | Text | Product sub-category |
| Product Name | Text | Full product name |
| Sales | Number | Revenue in USD |
| Quantity | Number | Units ordered |
| Discount | Number | Discount applied (0–1) |
| Profit | Number | Net profit in USD |
| Region | Text | East / West / Central / South |

---

## 📋 Sections Covered

| # | Section | Key Topics | Sheet |
|---|---------|-----------|-------|
| 1 | Basics of Excel | SUM, MAX, MIN, SMALL, LARGE, MEDIAN, TRANSPOSE, COUNT, YoY, CAGR | S1_Basics |
| 2 | Formatting | Currency, Conditional Format, Wrap Text, Format Painter | S2_Formatting |
| 3 | Sort & Filter | Date sort, Text sort, Color sort, Multi-level sort | S3_Sort_Filter |
| 4 | Dates | DATEDIF, TODAY, YEAR/MONTH/DAY, NETWORKDAYS | S4_Dates |
| 5 | Logical Functions | IF, AND, OR, nested IF, IFERROR | S5_Logical |
| 6 | Data Cleaning | UPPER/LOWER/PROPER, TRIM, LEN, LEFT/RIGHT/MID, SEARCH, FIND, CONCATENATE | S6_Data_Cleaning |
| 7 | Pivot Tables | Grouping, Date grouping, Blank handling, Custom groups | S7_Pivot |
| 8 | LOOKUP Formulas | VLOOKUP exact/approx, HLOOKUP, Named Ranges, IFERROR | S8_VLOOKUP |
| 9 | Conditional Aggregation | COUNTIF, SUMIF, AVERAGEIF, COUNTIFS, SUMIFS | S9_COUNTIF_SUMIF |
| 10 | Conditional Formatting | Color Scales, Data Bars, Icon Sets | S10_Cond_Format |
| 11 | Report Consolidation | Multi-sheet SUM, CONSOLIDATE feature, SUBTOTAL | S11_Consolidation |
| 12 | VBA Macros | Developer Tab, Record Macro, VBA Editor, Run methods | S12_Macros |

---

## 🔑 Key Formulas Quick Reference

### Section 1 – Basics
```excel
=SUM(B4:B15)              → Total sales
=MAX(B4:B15)              → Highest month
=MIN(B4:B15)              → Lowest month
=SMALL(B4:B15,2)          → 2nd lowest
=LARGE(B4:B15,3)          → 3rd highest
=MEDIAN(B4:B15)           → Median
=TRANSPOSE(B4:B15)        → Flip rows to columns
=POWER(EndVal/StartVal,1/(n-1))-1  → CAGR
```

### Section 4 – Dates
```excel
=C2-B2                           → Shipping days (Ship Date - Order Date)
=DATEDIF(B2,C2,"D")              → Days difference
=YEAR(B2)                        → Extract year from Order Date
=MONTH(B2)                       → Extract month
=NETWORKDAYS(B2,C2)              → Working days only
```

### Section 5 – Logical
```excel
=IF(D2>500,"High","Low")                          → Basic IF
=AND(D2>200,E2>0)                                 → Both conditions
=OR(D2>500,C2="Technology")                       → Either condition
=IF(AND(C2="Technology",D2>1000),"High Value Corporate","Standard")
=IFERROR(D2/F2,"No Discount")                     → Error handling
```

### Section 6 – Data Cleaning
```excel
=UPPER(A2)           → HELLO WORLD
=PROPER(A2)          → Hello World
=LOWER(A2)           → hello world
=TRIM(A2)            → removes extra spaces
=LEN(A2)             → character count
=LEFT(A2,5)          → first 5 chars
=RIGHT(A2,4)         → last 4 chars
=MID(A2,2,4)         → chars from position 2, length 4
=SEARCH("word",A2)   → position (case-insensitive)
=FIND("Word",A2)     → position (case-sensitive)
=A2&" "&B2           → join text with ampersand
=CONCATENATE(A2," ",B2)  → same result
```

### Section 8 – LOOKUP
```excel
=VLOOKUP(lookup_val, table, col_index, FALSE)     → Exact match
=VLOOKUP(lookup_val, table, col_index, TRUE)      → Approximate match
=IFERROR(VLOOKUP(A2,Table,2,FALSE),"Not Found")  → With error handling
=HLOOKUP(lookup_val, table, row_index, FALSE)     → Horizontal lookup
```

### Section 9 – Conditional Aggregation
```excel
=COUNTIF(B:B,"Technology")                        → Count by category
=SUMIF(B:B,"Technology",E:E)                      → Sum by category
=AVERAGEIF(D:D,"West",E:E)                        → Average by region
=SUMIFS(E:E,B:B,"Furniture",D:D,"West")           → Multi-criteria sum
=COUNTIFS(B:B,"Technology",D:D,"West")            → Multi-criteria count
```

### Section 11 – Consolidation
```excel
=SUBTOTAL(9,B2:B100)    → Sum (ignores filtered rows)
=SUBTOTAL(1,B2:B100)    → Average
=SUBTOTAL(2,B2:B100)    → Count
=SUBTOTAL(4,B2:B100)    → Max
=SUBTOTAL(5,B2:B100)    → Min
```

---

## 🚀 How to Use This Repo

1. **Clone the repo**
   ```bash
   git clone https://github.com/YOUR_USERNAME/excel-assignment.git
   cd excel-assignment
   ```

2. **Open the solution file**
   ```
   solutions/Excel_Assignment_Complete.xlsx
   ```

3. **Navigate sheets** — each section has its own tab

4. **Reference formulas** in `docs/formula_cheatsheet.md`

---

## 📌 Important Notes

- All formulas use **Superstore dataset** columns
- File format: `.xlsx` (Excel 2016+)
- For VBA macros (Section 12): save as `.xlsm` and enable macros
- Pivot Tables: Insert → PivotTable (openpyxl cannot auto-generate pivot cache — create manually from S7_Pivot data)

---

## 👤 Author

**Your Name Here**
- Assignment: Excel Practical — Module 2
- Dataset: Tableau Sample Superstore Sales (9,994 rows)

---

*Built with Microsoft Excel + Python (openpyxl) · Superstore Dataset*
