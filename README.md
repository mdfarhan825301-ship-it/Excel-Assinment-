# 📊 Excel Practical Assignment Portfolio
### Hospital Administration Data — Complete Excel Skills Showcase

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Data Analytics](https://img.shields.io/badge/Data_Analytics-0078D4?style=for-the-badge&logo=powerbi&logoColor=white)
![GitHub](https://img.shields.io/badge/GitHub-181717?style=for-the-badge&logo=github&logoColor=white)
![Portfolio](https://img.shields.io/badge/Portfolio_Project-FF6B6B?style=for-the-badge&logo=notion&logoColor=white)
![Microsoft Office](https://img.shields.io/badge/Microsoft_Office-D83B01?style=for-the-badge&logo=microsoft-office&logoColor=white)
![Learning](https://img.shields.io/badge/Learning_Project-8A2BE2?style=for-the-badge&logo=duolingo&logoColor=white)

---

## 📌 Project Overview

This repository is a **production-quality Excel skills portfolio** built on a real-world **Hospital Administration Dataset** sourced from Kaggle. It covers 12 major Excel competency areas — from basic formula construction to VBA macro automation — organised as a structured assignment series suitable for data analyst roles, Excel certification practice, and college-level coursework.

Every formula, Pivot Table, and lookup in this repository is anchored to the hospital dataset (Patient billing, admission records, department data, clinical outcomes), making all examples directly applicable to real healthcare analytics scenarios.

---

## 🎯 Objectives

- Demonstrate end-to-end Excel proficiency across 12 skill categories
- Build reusable, portfolio-ready Excel workbook examples
- Provide a reference guide for data analysts working in healthcare or operations domains
- Create learning resources suitable for beginners to intermediate Excel practitioners
- Showcase analytical thinking through real-world hospital data scenarios

---

## 📁 Repository Structure

```
excel-assignment/
├── README.md                          ← This file
├── .gitignore                         ← Standard ignores for Excel/OS/IDE
├── data/
│   └── sample_data.csv                ← 500-row hospital administration dataset
├── solutions/
│   └── Excel_Assignment_Complete.xlsx ← Complete workbook (12 worksheets)
└── docs/
    └── formula_cheatsheet.md          ← Formula reference for all 12 sections
```

---

## 🧰 Skills Demonstrated

| Skill Area | Tools / Techniques |
|---|---|
| Formula Engineering | SUM, AVERAGE, LARGE, SMALL, POWER (CAGR), MEDIAN |
| Logical Analysis | IF, AND, OR, Nested IF, IFS, IFERROR, SWITCH |
| Text Data Cleaning | TRIM, UPPER/LOWER/PROPER, LEFT/RIGHT/MID, TEXTJOIN |
| Date Intelligence | DATEDIF, NETWORKDAYS, EOMONTH, WEEKDAY, TEXT |
| Data Retrieval | VLOOKUP, HLOOKUP, INDEX+MATCH, XLOOKUP, Named Ranges |
| Conditional Analytics | COUNTIF/S, SUMIF/S, AVERAGEIF/S |
| Data Visualisation | Conditional Formatting, Color Scales, Data Bars, Icon Sets |
| Reporting | Pivot Tables, Calculated Fields, Multi-Sheet Consolidation |
| Automation | VBA Macros, Auto-Formatting, Report Refresh, Dict Aggregation |
| Formatting | Custom Number Formats, Currency, Percentages, Dates |

---

## 📋 Sections Summary Table

| Section | Worksheet Name | Topics Covered | Practical Scenario |
|:---:|---|---|---|
| 01 | `01_Basic_Formulas` | SUM, MAX, MIN, MEDIAN, SMALL, LARGE, COUNT, COUNTA, COUNTBLANK, CAGR, YoY Growth | Total hospital revenue, LOS benchmarking, billing outliers |
| 02 | `02_Formatting` | Currency, Percentage, Date formats, Wrap Text, Merge & Center, Custom Format Codes | ₹ billing display, percentage recovery rates, report-ready dates |
| 03 | `03_Sort_Filter` | Sort A→Z/Z→A, Multi-level Sort, Custom Sort, Basic & Advanced Filters, Sort by Color | Patient priority sorting, department filtering, date range queries |
| 04 | `04_Date_Functions` | DATEDIF, TODAY, DATE, YEAR, MONTH, NETWORKDAYS, EOMONTH, WEEKDAY | Length-of-stay calculation, billing day counts, age from DOB |
| 05 | `05_Logical_Functions` | IF, AND, OR, Nested IF, IFERROR, IFS, SWITCH | Risk flagging, billing tier assignment, age group classification |
| 06 | `06_Text_Functions` | UPPER/LOWER/PROPER, TRIM, LEN, LEFT/RIGHT/MID, FIND, SEARCH, CONCAT, TEXTJOIN | Patient name normalisation, ID parsing, data cleaning from imports |
| 07 | `07_Pivot_Tables` | Group by Month/Quarter/Year, Blank Handling, Calculated Fields, GETPIVOTDATA | Monthly revenue trends, department profitability, doctor workload |
| 08 | `08_Lookups` | VLOOKUP (Exact & Approx), HLOOKUP, INDEX+MATCH, XLOOKUP, IFERROR, Named Ranges | Patient record retrieval, billing tier lookup, doctor-to-department mapping |
| 09 | `09_IF_Functions` | COUNTIF/S, SUMIF/S, AVERAGEIF/S with single & multi-criteria | Cardiology revenue, Dr. Sharma 2023 billings, ICU patient count |
| 10 | `10_Conditional_Formatting` | Color Scales, Data Bars, Icon Sets, Top/Bottom Rules, Formula Rules, Duplicate Detection | Billing heat maps, LOS bar charts, mortality case highlighting |
| 11 | `11_Consolidation` | SUBTOTAL (function codes 1–9, 109), Multi-Sheet Consolidation, 3D References | Filter-aware revenue totals, branch-level roll-up, data completeness |
| 12 | `12_VBA_Macros` | Developer Tab, Record/Run Macros, VBA Editor, Button Assignment, 3 commented scripts | Auto-format data table, timestamp insertion, dept summary generator |

---

## 🔢 Formula Quick Reference

| Formula | Use in This Dataset | Example |
|---|---|---|
| `=SUM(S2:S501)` | Total patient revenue | Sum of all Total_Bill |
| `=COUNTIF(F:F,"Cardiology")` | Count by department | Cardiology admissions |
| `=SUMIFS(S:S,F:F,"Oncology",M:M,"Private")` | Multi-criteria revenue | Oncology + Private ward |
| `=DATEDIF(I2,J2,"D")` | Length of stay in days | Admission to Discharge |
| `=VLOOKUP("PID0001",A:T,19,FALSE)` | Patient bill lookup | Total_Bill by Patient_ID |
| `=IF(C2>65,"Senior","Non-Senior")` | Geriatric flag | Age-based classification |
| `=SUBTOTAL(9,S2:S501)` | Filter-aware revenue sum | Visible rows only |
| `=IFERROR(VLOOKUP(A2,A:T,19,0),"Not Found")` | Safe lookup | Prevents #N/A errors |
| `=TEXTJOIN(", ",TRUE,H2:H5)` | Combine diagnoses | Comma-separated list |
| `=POWER(S501/S2,1/2)-1` | Revenue CAGR | 2-year compound growth |

---

## 📂 Dataset Columns

| Column | Data Type | Description |
|---|---|---|
| Patient_ID | Text | Unique patient identifier (PID0001–PID0500) |
| Patient_Name | Text | Anonymised patient name |
| Age | Integer | Patient age in years |
| Gender | Text | Male / Female |
| Blood_Group | Text | ABO+Rh blood group |
| Department | Text | Clinical department (10 departments) |
| Doctor_Name | Text | Attending physician |
| Diagnosis | Text | Primary diagnosis |
| Admission_Date | Date | Date of hospital admission |
| Discharge_Date | Date | Date of discharge |
| Length_of_Stay | Integer | Days in hospital |
| Admission_Type | Text | Emergency / Elective / Referral |
| Ward_Type | Text | General / Semi-Private / Private / ICU / Day Care |
| Insurance_Type | Text | CGHS / ESI / Private / Self-pay / Ayushman Bharat |
| Daily_Rate | Integer | Per-day room charge (₹) |
| Medicine_Cost | Integer | Pharmaceutical cost (₹) |
| Lab_Cost | Integer | Laboratory & diagnostic cost (₹) |
| Procedure_Cost | Integer | Surgical/procedure cost (₹) |
| Total_Bill | Integer | Total episode cost (₹) |
| Discharge_Status | Text | Recovered / Transferred / AMA / Deceased / Follow-up Required |

---

## 🚀 How to Use This Repository

### Option 1 — Download and Explore
1. Clone or download the repository
2. Open `solutions/Excel_Assignment_Complete.xlsx` in Microsoft Excel 2016+
3. Navigate through the 12 worksheets using the sheet tabs at the bottom
4. Formulas referencing the `Data` sheet will work as-is
5. For VBA macros: save a copy as `.xlsm` before running macros (File → Save As → Excel Macro-Enabled Workbook)

### Option 2 — Build From Scratch (Learning Mode)
1. Import `data/sample_data.csv` into a new Excel workbook
2. Use `docs/formula_cheatsheet.md` as your formula guide
3. Recreate each worksheet section by section following the README structure
4. Compare your output with the provided solution workbook

### Option 3 — Reference Only
- Browse `docs/formula_cheatsheet.md` for a comprehensive formula reference
- Each formula includes syntax, example, output, use case, common errors, and tips

---

## 👩‍💼 Who This Project Is For

| Audience | How to Use |
|---|---|
| **Data Analyst Job Seekers** | Add to portfolio; demonstrate Excel competency in interviews |
| **Excel Beginners** | Work through sections 1–6 sequentially as a structured course |
| **Intermediate Users** | Focus on sections 7–11 for Pivot Tables, Lookups, and Advanced CF |
| **Healthcare Analysts** | Directly adapt formulas to hospital billing and clinical data |
| **College Students** | Use as a model for Excel-based data analysis assignments |
| **Trainers / Educators** | Adapt as a structured Excel training curriculum with exercises |

---

## 🎓 Key Learning Outcomes

After completing this assignment portfolio, you will be able to:

- ✅ Write and debug complex nested Excel formulas with zero errors
- ✅ Clean and transform raw imported data using text and date functions
- ✅ Build dynamic Pivot Tables with calculated fields and date grouping
- ✅ Design professional workbooks with consistent formatting and colour coding
- ✅ Implement conditional formatting for data-driven visual analytics
- ✅ Use VLOOKUP, INDEX/MATCH, and XLOOKUP for data retrieval tasks
- ✅ Write VBA macros for repetitive formatting and reporting tasks
- ✅ Apply SUBTOTAL for filter-aware aggregations in live dashboards
- ✅ Perform multi-criteria analysis with SUMIFS and COUNTIFS
- ✅ Document and structure Excel workbooks to a professional standard

---

## 🖼️ Screenshots

> **Add screenshots of your completed workbook here**

| Sheet | Preview |
|---|---|
| 01_Basic_Formulas | *(screenshot placeholder)* |
| 07_Pivot_Tables | *(screenshot placeholder)* |
| 10_Conditional_Formatting | *(screenshot placeholder)* |
| 12_VBA_Macros | *(screenshot placeholder)* |

---

## 🔮 Future Improvements

- [ ] Add Power Query (M Language) section for ETL transformations
- [ ] Add Excel Charts section (Bar, Line, Waterfall, Combo charts)
- [ ] Integrate Power Pivot for data model relationships
- [ ] Add LAMBDA and LET functions (Excel 365+)
- [ ] Create interactive dashboard using slicers and named ranges
- [ ] Add Python/pandas equivalent for each Excel formula

---

## 👤 Author

**Excel Portfolio Project**
- Dataset: [Hospital Administration Data — Kaggle](https://www.kaggle.com/datasets/shivavashishtha/hospital-administration-data/)
- Built with: Microsoft Excel, openpyxl (Python), VS Code

---

## 📄 License

This project is licensed for educational and portfolio use. Dataset sourced from Kaggle under its respective licence. Original data by Shiva Vashishtha.

---

*"Data is the new oil; Excel is the refinery every analyst must master."*
