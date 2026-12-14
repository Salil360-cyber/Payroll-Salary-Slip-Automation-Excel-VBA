# Payroll Reporting & Salary Slip Automation (Excel + VBA + Generative AI)

HR exports employee data from several systems. It arrives messy, and someone copies figures by hand into 300 salary slips every month. This workbook cleans the data, calculates every salary, and creates all 300 salary slips as PDFs with one click.

> **Course project. All data is synthetic** (fictional company "Apex Forge Industries"). PF at 12% of basic and ₹200 professional tax are common Indian payroll settings, used here for practice.

![Sample salary slip](images/sample_slip.png)

> **How this was built:** with AI assistance. AI tools (such as Claude, ChatGPT or Gemini) helped with the code, formulas, data and documentation. Author: Salil Gokhale.

## Results (November 2026 pay month)

| What | Result |
| --- | --- |
| Raw rows → unique employees | 320 → **300** |
| Types of data issues fixed and logged | **12** (20 duplicate rows, 15 spellings for 8 departments, text dates, text numbers…) |
| Monthly net payroll | ₹1,28,16,618 |
| Average net salary | ₹42,722 |
| Salary slips | 1 PDF per employee, one click (VBA) |
| Built-in checks | Department headcount total = employee count ("OK"); slip net pay = table net pay (✔) |

## How it works

1. **Clean** — `Raw_Data` (320 rows) → `Cleaning_Steps` (Excel functions: TRIM, PROPER, UPPER, SUBSTITUTE, VALUE, DATE, COUNTIF) → `Clean_Data` (table `tblEmployees`, 300 rows). Every fix is listed in `Cleaning_Log`, with the number of rows it touched counted live by formula.
2. **Connect** — employees, departments and salary grades are linked with **INDEX-MATCH**. `Employee_Lookup` shows anyone's full record from one Employee ID.
3. **Calculate** — HRA, special allowance, conveyance, gross, loss of pay, PF, professional tax, total deductions and net pay (columns L–T of `Clean_Data`). Rates live in `Settings`, not inside formulas.
4. **Report** — `Dashboard` (headcount, net payroll, average salary and attendance by department, with SUMIFS/COUNTIF) and a **PivotTable** in `Pivot_Summary` that refreshes when the file opens.
5. **Automate** — `Salary_Slip` fills itself for one Employee ID. The VBA macro `GenerateAllSalarySlips` writes each ID in turn, recalculates and saves the slip as a PDF, then reports how many slips it made and how long it took.

### Salary rules

```
Gross        = Basic + HRA + Special allowance + Conveyance
Loss of pay  = Gross ÷ Working days × (Working days − Days present)
PF           = 12% of Basic
Net pay      = Gross − (Loss of pay + PF + Professional tax)
```

Example (EMP1001, 25 of 26 days): gross ₹1,32,550 − deductions ₹14,574 = **net ₹1,17,976**.

## The 12 data issues

| # | Issue | Fix |
| --- | --- | --- |
| 1 | Employee IDs typed inconsistently (`emp1027`, `EMP-1003`) | UPPER + SUBSTITUTE + TRIM |
| 2 | Names in mixed case, extra spaces | PROPER + TRIM |
| 3 | Gender coded 8 ways | IF + LEFT + UPPER |
| 4 | 15 spellings for 8 departments | UPPER + TRIM, then INDEX-MATCH on a mapping table |
| 5 | Designations in lowercase | PROPER + TRIM |
| 6 | Grades with case/space issues | UPPER + TRIM |
| 7 | Joining dates stored as text in two formats | ISNUMBER test, then DATE + LEFT/MID/RIGHT |
| 8 | Cities in mixed case or blank | PROPER + TRIM; blank → "Not Provided" |
| 9 | Emails blank or in capitals | LOWER + TRIM; blank → "Missing" |
| 10 | Days present stored as text | VALUE + TRIM |
| 11 | Basic salary stored as text with commas | VALUE + SUBSTITUTE + TRIM |
| 12 | 20 exact duplicate rows | COUNTIF running count, then Remove Duplicates |

## How to run the macro

1. Open `excel/Employee_Automation_Dashboard.xlsx` and save it as **.xlsm**.
2. Alt + F11 → File → Import File → `vba/SalarySlip_Automation.bas`.
3. Add a button on `Dashboard` linked to `GenerateAllSalarySlips`, and click it. PDFs are saved in a `Salary_Slips_<month>` folder next to the workbook.

The VBA was written with help from a generative AI assistant, then read line by line and tested.

## Files

```
excel/   Employee_Automation_Dashboard.xlsx   workbook (13 sheets)
vba/     SalarySlip_Automation.bas            macro: all slips, current slip, refresh
sample/  Sample_Slip_EMP1001_Rina_Iyer.pdf    one generated slip
images/  sample_slip.png
```

**Author:** [Salil Gokhale](https://www.linkedin.com/in/salil-gokhale-analytics) · [GitHub](https://github.com/Salil360-cyber)
