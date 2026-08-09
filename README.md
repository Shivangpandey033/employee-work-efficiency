# 📈 Employee Work Efficiency Analysis (Excel)

Analyzes employee performance metrics and provides a live KPI dashboard
to monitor productivity and operational efficiency across departments —
built entirely in Excel with formulas (no hardcoded numbers).

## 📁 Project Structure

```
employee-work-efficiency/
├── Employee_Work_Efficiency.xlsx   # main workbook (data + dashboard)
├── raw_rows.csv                    # source data used to populate the sheet
├── build_workbook.py               # script that generated the workbook
└── README.md
```

## 📊 Workbook Overview

**Sheet 1 — Employee Data**
Raw records for 80 employees across 6 departments (Sales, Operations,
Customer Support, IT, Finance, Marketing), with two calculated columns:

- `Task Completion %` = `TasksCompleted / TasksAssigned`
- `Efficiency %` = output rate per hour worked, normalized against
  target hours — `(TasksCompleted/HoursWorked) / (TasksAssigned/TargetHours)`

**Sheet 2 — Dashboard**
- KPI cards: Total Employees, Avg Task Completion %, Avg Efficiency %, Total Output Units
- Department-wise summary table (employee count, avg completion %, avg efficiency %, total output)
- Bar chart: Average Efficiency % by Department

All KPI cards and the summary table are live formulas
(`AVERAGE`, `AVERAGEIF`, `SUMIF`, `COUNTIF`, `COUNTA`) referencing the
Employee Data sheet — updating the raw data automatically updates the
whole dashboard.

## 🔍 Key Insights

- Overall average efficiency across the company: **~85%**
- Customer Support and Operations show the highest efficiency
- Finance and Marketing have the lowest task completion rates — worth
  investigating workload or process bottlenecks

## ▶️ How to Use

1. Open `Employee_Work_Efficiency.xlsx` in Excel (or LibreOffice Calc / Google Sheets).
2. Check the **Dashboard** tab first for the summary view and chart.
3. Edit any row in **Employee Data** — all KPIs and the chart recalculate automatically.

## 🔁 Regenerating the Data

```bash
pip install openpyxl pandas
python build_workbook.py
```

## ✍️ Author

**Shivang Pandey** – Data Analyst
[LinkedIn](https://www.linkedin.com/in/shivang-pandey-2a489a418/)
