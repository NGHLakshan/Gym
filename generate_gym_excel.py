import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
import datetime
import os

gym_dir = r"c:\Users\Hasindu\Desktop\Gym"
if not os.path.exists(gym_dir):
    os.makedirs(gym_dir)

filepath = os.path.join(gym_dir, "Gym_Management.xlsx")

wb = openpyxl.Workbook()
wb.remove(wb.active) # Remove default sheet

# 1. Members
ws_members = wb.create_sheet("Members")
headers1 = ["Member ID", "Name", "Phone", "Gender", "Join Date", "Membership Plan", "Monthly Fee", "Status", "Height (cm)", "Weight (kg)", "Address"]
ws_members.append(headers1)
for col in range(1, len(headers1) + 1):
    ws_members.cell(row=1, column=col).font = Font(bold=True)

dv_plan = DataValidation(type="list", formula1='"Monthly,Annual,Daily"', allow_blank=True)
dv_status = DataValidation(type="list", formula1='"Active,Inactive"', allow_blank=True)
ws_members.add_data_validation(dv_plan)
ws_members.add_data_validation(dv_status)
dv_plan.add("F2:F1000")
dv_status.add("H2:H1000")

ws_members.append(["M001", "Kasun Perera", "077xxxxxxx", "Male", "2026-03-10", "Monthly", 4000, "Active", 175, 70, "123 Main St, Kandy"])
ws_members.append(["M015", "Nimal Silva", "071xxxxxxx", "Male", "2026-03-12", "Monthly", 4000, "Inactive", 180, 85, "456 Park Rd, Galle"])
ws_members.append(["M002", "Saman Kumara", "072xxxxxxx", "Male", "2026-03-15", "Annual", 40000, "Active", 168, 65, "789 Lake Rd, Colombo"])

# 2. Attendance
ws_attendance = wb.create_sheet("Attendance")
headers2 = ["Date", "Member ID", "Member Name", "Check In", "Check Out", "Total Time"]
ws_attendance.append(headers2)
for col in range(1, len(headers2) + 1):
    ws_attendance.cell(row=1, column=col).font = Font(bold=True)

dv_members = DataValidation(type="list", formula1="Members!$A$2:$A$1000", allow_blank=True)
ws_attendance.add_data_validation(dv_members)
dv_members.add("B2:B1000")

for r in range(2, 500):
    ws_attendance.cell(row=r, column=3).value = f'=IF(B{r}="","",XLOOKUP(B{r},Members!A:A,Members!B:B,""))'
    cell_time = ws_attendance.cell(row=r, column=6)
    cell_time.value = f'=IF(AND(D{r}<>"",E{r}<>""),E{r}-D{r},"")'
    cell_time.number_format = '[h]:mm'

ws_attendance.cell(row=2, column=1).value = "2026-03-10"
ws_attendance.cell(row=2, column=2).value = "M001"
ws_attendance.cell(row=2, column=4).value = datetime.time(6, 10)
ws_attendance.cell(row=2, column=5).value = datetime.time(7, 20)

ws_attendance.cell(row=3, column=1).value = "2026-03-10"
ws_attendance.cell(row=3, column=2).value = "M002"
ws_attendance.cell(row=3, column=4).value = datetime.time(17, 30)
ws_attendance.cell(row=3, column=5).value = datetime.time(19, 00)

# 3. Payments
ws_payments = wb.create_sheet("Payments")
headers3 = ["Payment ID", "Member ID", "Member Name", "Date", "Amount", "Month", "Status"]
ws_payments.append(headers3)
for col in range(1, len(headers3) + 1):
    ws_payments.cell(row=1, column=col).font = Font(bold=True)

ws_payments.append(["P001", "M001", "Kasun Perera", "2026-03-01", 4000, "March", "Paid"])
ws_payments.append(["P002", "M002", "Saman Kumara", "2026-03-15", 40000, "March", "Paid"])

# 4. Summary & 5. Dashboard
ws_summary = wb.create_sheet("Summary")
ws_dashboard = wb.create_sheet("Dashboard")

ws_summary.append(["Metric", "Value"])
ws_summary.cell(row=1, column=1).font = Font(bold=True)
ws_summary.cell(row=1, column=2).font = Font(bold=True)

ws_summary.append(["Total Members", '=COUNTA(Members!A:A)-1']) # row 2
ws_summary.append(["Active Members", '=COUNTIF(Members!H:H,"Active")']) # row 3
ws_summary.append(["Today Attendance", '=COUNTIF(Attendance!A:A, TODAY())']) # row 4
ws_summary.append(["Monthly Income", '=SUM(Payments!E:E)']) # row 5

# Income by Month
ws_summary.append([]) # row 6
ws_summary.append(["Month", "Income"]) # row 7
ws_summary.append(["January", 0]) # row 8
ws_summary.append(["February", 0]) # row 9
ws_summary.append(["March", 44000]) # row 10

# Membership Plans
ws_summary.append([]) # row 11
ws_summary.append(["Plan", "Count"]) # row 12
ws_summary.append(["Monthly", 2]) # row 13
ws_summary.append(["Annual", 1]) # row 14
ws_summary.append(["Daily", 0]) # row 15

# Daily Attendance
ws_summary.append([]) # row 16
ws_summary.append(["Date", "Attendance"]) # row 17
ws_summary.append(["2026-03-08", 0]) # row 18
ws_summary.append(["2026-03-09", 0]) # row 19
ws_summary.append(["2026-03-10", 2]) # row 20

# Dashboard Aesthetics
ws_dashboard.append(["Gym Dashboard"])
ws_dashboard.cell(row=1, column=1).font = Font(size=20, bold=True)
ws_dashboard.merge_cells('A1:E1')
ws_dashboard.cell(row=1, column=1).alignment = Alignment(horizontal='center')

ws_dashboard.cell(row=3, column=1).value = "Total Members"
ws_dashboard.cell(row=4, column=1).value = '=Summary!B2'
ws_dashboard.cell(row=3, column=2).value = "Active Members"
ws_dashboard.cell(row=4, column=2).value = '=Summary!B3'
ws_dashboard.cell(row=3, column=3).value = "Today Attendance"
ws_dashboard.cell(row=4, column=3).value = '=Summary!B4'
ws_dashboard.cell(row=3, column=4).value = "Monthly Income"
ws_dashboard.cell(row=4, column=4).value = '=Summary!B5'

for col in range(1, 5):
    ws_dashboard.cell(row=3, column=col).font = Font(bold=True, color="FFFFFF")
    ws_dashboard.cell(row=3, column=col).fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    ws_dashboard.cell(row=4, column=col).font = Font(size=14, bold=True)
    ws_dashboard.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 18

try:
    bar_chart = BarChart()
    bar_chart.title = "Monthly Income"
    bar_chart.y_axis.title = 'Income (Rs)'
    bar_chart.x_axis.title = 'Month'
    data = Reference(ws_summary, min_col=2, min_row=7, max_row=10, max_col=2)
    cats = Reference(ws_summary, min_col=1, min_row=8, max_row=10)
    bar_chart.add_data(data, titles_from_data=True)
    bar_chart.set_categories(cats)
    ws_dashboard.add_chart(bar_chart, "A6")

    pie_chart = PieChart()
    pie_chart.title = "Membership Plans"
    labels_pie = Reference(ws_summary, min_col=1, min_row=13, max_row=15)
    data_pie = Reference(ws_summary, min_col=2, min_row=12, max_row=15)
    pie_chart.add_data(data_pie, titles_from_data=True)
    pie_chart.set_categories(labels_pie)
    ws_dashboard.add_chart(pie_chart, "E6")

    line_chart = LineChart()
    line_chart.title = "Daily Attendance"
    line_chart.y_axis.title = 'Users'
    line_chart.x_axis.title = 'Date'
    data_line = Reference(ws_summary, min_col=2, min_row=17, max_row=20)
    cats_line = Reference(ws_summary, min_col=1, min_row=18, max_row=20)
    line_chart.add_data(data_line, titles_from_data=True)
    line_chart.set_categories(cats_line)
    ws_dashboard.add_chart(line_chart, "A21")
except Exception as e:
    print("Warning: Charts skipped due to error: " + str(e))

for sheet in wb.worksheets:
    if sheet.title == "Dashboard": continue
    for col in sheet.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2)
        sheet.column_dimensions[column].width = adjusted_width

wb.save(filepath)
print(f"Successfully generated Gym Management Excel file at {filepath}")
