"""
build_workbook.py
Builds Employee_Work_Efficiency.xlsx — a raw data sheet with
formula-driven KPIs (Task Completion %, Efficiency %) and a
Dashboard sheet with summary KPIs and a chart, all built with
live Excel formulas (SUMIFS/AVERAGEIFS/COUNTIFS), not hardcoded values.
"""

import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

FONT = "Arial"

# ---------------------------------------------------------------
# Load raw rows
# ---------------------------------------------------------------
with open("raw_rows.csv") as f:
    reader = csv.reader(f)
    header = next(reader)
    rows = list(reader)

wb = Workbook()

# =================================================================
# Sheet 1: Employee Data
# =================================================================
ws = wb.active
ws.title = "Employee Data"

headers = ["EmployeeID", "Name", "Department", "TasksAssigned", "TasksCompleted",
           "HoursWorked", "TargetHours", "OutputUnits",
           "Task Completion %", "Efficiency %"]

header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(name=FONT, bold=True, color="FFFFFF", size=11)
thin = Side(style="thin", color="D9D9D9")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

for col, h in enumerate(headers, start=1):
    c = ws.cell(row=1, column=col, value=h)
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border

for r_idx, row in enumerate(rows, start=2):
    emp_id, name, dept, tasks_assigned, tasks_completed, hours_worked, target_hours, output_units = row
    ws.cell(row=r_idx, column=1, value=emp_id)
    ws.cell(row=r_idx, column=2, value=name)
    ws.cell(row=r_idx, column=3, value=dept)
    ws.cell(row=r_idx, column=4, value=int(tasks_assigned))
    ws.cell(row=r_idx, column=5, value=int(tasks_completed))
    ws.cell(row=r_idx, column=6, value=float(hours_worked))
    ws.cell(row=r_idx, column=7, value=float(target_hours))
    ws.cell(row=r_idx, column=8, value=int(output_units))
    # Task Completion % = TasksCompleted / TasksAssigned
    ws.cell(row=r_idx, column=9, value=f"=E{r_idx}/D{r_idx}")
    # Efficiency % = (TasksCompleted / HoursWorked) normalized against
    # a benchmark of (TargetHours-based expected tasks); simplified as
    # output per hour relative to target hours
    ws.cell(row=r_idx, column=10, value=f"=(E{r_idx}/F{r_idx})/(D{r_idx}/G{r_idx})")

    for col in range(1, 11):
        ws.cell(row=r_idx, column=col).border = border
        ws.cell(row=r_idx, column=col).font = Font(name=FONT, size=10)

    ws.cell(row=r_idx, column=9).number_format = "0.0%"
    ws.cell(row=r_idx, column=10).number_format = "0.0%"

# Column widths
widths = [12, 18, 18, 15, 16, 13, 13, 13, 17, 13]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.freeze_panes = "A2"
last_row = len(rows) + 1

# =================================================================
# Sheet 2: Dashboard
# =================================================================
dash = wb.create_sheet("Dashboard")
dash.sheet_view.showGridLines = False

title_font = Font(name=FONT, bold=True, size=16, color="1F4E78")
dash["B2"] = "Employee Work Efficiency Dashboard"
dash["B2"].font = title_font

label_font = Font(name=FONT, size=10, color="595959")
value_font = Font(name=FONT, bold=True, size=20, color="1F4E78")
kpi_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

def kpi_card(cell_label, cell_value, row, col, label, formula, num_format=None):
    lbl = dash.cell(row=row, column=col, value=label)
    lbl.font = label_font
    val = dash.cell(row=row + 1, column=col, value=formula)
    val.font = value_font
    if num_format:
        val.number_format = num_format
    for r in (row, row + 1):
        dash.cell(row=r, column=col).fill = kpi_fill

# KPI row
kpi_card(None, None, 4, 2, "Total Employees",
          f"=COUNTA('Employee Data'!A2:A{last_row})")
kpi_card(None, None, 4, 4, "Avg Task Completion %",
          f"=AVERAGE('Employee Data'!I2:I{last_row})", "0.0%")
kpi_card(None, None, 4, 6, "Avg Efficiency %",
          f"=AVERAGE('Employee Data'!J2:J{last_row})", "0.0%")
kpi_card(None, None, 4, 8, "Total Output Units",
          f"=SUM('Employee Data'!H2:H{last_row})")

for col in (2, 4, 6, 8):
    dash.column_dimensions[get_column_letter(col)].width = 20

# ---------------------------------------------------------------
# Department summary table (used to drive the chart)
# ---------------------------------------------------------------
dash["B8"] = "Department-wise Summary"
dash["B8"].font = Font(name=FONT, bold=True, size=12, color="1F4E78")

dept_headers = ["Department", "Employees", "Avg Task Completion %", "Avg Efficiency %", "Total Output"]
for col, h in enumerate(dept_headers, start=2):
    c = dash.cell(row=9, column=col, value=h)
    c.font = header_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="center")
    c.border = border

departments = sorted(set(r[2] for r in rows))
for i, dept in enumerate(departments, start=10):
    dash.cell(row=i, column=2, value=dept).border = border
    dash.cell(row=i, column=3,
        value=f"=COUNTIF('Employee Data'!C2:C{last_row},B{i})").border = border
    c4 = dash.cell(row=i, column=4,
        value=f"=AVERAGEIF('Employee Data'!C2:C{last_row},B{i},'Employee Data'!I2:I{last_row})")
    c4.number_format = "0.0%"
    c4.border = border
    c5 = dash.cell(row=i, column=5,
        value=f"=AVERAGEIF('Employee Data'!C2:C{last_row},B{i},'Employee Data'!J2:J{last_row})")
    c5.number_format = "0.0%"
    c5.border = border
    c6 = dash.cell(row=i, column=6,
        value=f"=SUMIF('Employee Data'!C2:C{last_row},B{i},'Employee Data'!H2:H{last_row})")
    c6.border = border
    for col in (2, 3, 4, 5, 6):
        dash.cell(row=i, column=col).font = Font(name=FONT, size=10)

dept_last_row = 9 + len(departments)

# ---------------------------------------------------------------
# Chart: Avg Efficiency % by Department
# ---------------------------------------------------------------
chart = BarChart()
chart.title = "Average Efficiency % by Department"
chart.style = 10
chart.y_axis.title = "Efficiency %"
chart.x_axis.title = "Department"
chart.height = 8
chart.width = 18

data = Reference(dash, min_col=5, min_row=9, max_row=dept_last_row)
cats = Reference(dash, min_col=2, min_row=10, max_row=dept_last_row)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.legend = None

dash.add_chart(chart, "H9")

wb.save("Employee_Work_Efficiency.xlsx")
print("Saved Employee_Work_Efficiency.xlsx")
