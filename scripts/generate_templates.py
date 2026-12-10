import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from pathlib import Path

STYLES = [
    {"name": "executive_navy", "primary": "1B365D", "accent": "D9E1F2", "font": "Calibri", "layout": "top_banner"},
    {"name": "terracotta_warm", "primary": "9C4221", "accent": "FDECE6", "font": "Georgia", "layout": "sidebar_summary"},
    {"name": "forest_ledger", "primary": "1E4620", "accent": "E2EFDA", "font": "Arial", "layout": "kpi_cards"},
    {"name": "slate_minimal", "primary": "334155", "accent": "F1F5F9", "font": "Segoe UI", "layout": "clean_grid"},
    {"name": "midnight_gold", "primary": "1F2937", "accent": "FEF3C7", "font": "Cambria", "layout": "top_banner"},
    {"name": "ocean_teal", "primary": "0F766E", "accent": "CCFBF1", "font": "Verdana", "layout": "kpi_cards"},
    {"name": "plum_modern", "primary": "581C87", "accent": "F3E8FF", "font": "Calibri", "layout": "sidebar_summary"},
    {"name": "crimson_audit", "primary": "881337", "accent": "FFE4E6", "font": "Tahoma", "layout": "clean_grid"},
    {"name": "cobalt_corp", "primary": "1D4ED8", "accent": "DBEAFE", "font": "Arial", "layout": "top_banner"},
    {"name": "olive_earth", "primary": "3F6212", "accent": "ECFCCB", "font": "Georgia", "layout": "kpi_cards"},
    {"name": "charcoal_mono", "primary": "18181B", "accent": "E4E4E7", "font": "Consolas", "layout": "clean_grid"},
    {"name": "amber_classic", "primary": "92400E", "accent": "FEF3C7", "font": "Trebuchet MS", "layout": "sidebar_summary"},
    {"name": "indigo_tech", "primary": "3730A3", "accent": "E0E7FF", "font": "Segoe UI", "layout": "top_banner"},
    {"name": "emerald_growth", "primary": "065F46", "accent": "D1FAE5", "font": "Calibri", "layout": "kpi_cards"},
    {"name": "burgundy_serif", "primary": "7F1D1D", "accent": "FEE2E2", "font": "Times New Roman", "layout": "clean_grid"},
]

CATEGORY_SPECS = {
    "business": ("Quarterly Revenue & Expense Tracker", ["Department", "Q1 Actual", "Q2 Actual", "Q3 Target", "Q4 Target", "Annual Total"]),
    "personal": ("Monthly Household & Goal Planner", ["Category", "Planned", "Actual", "Difference", "Status", "Notes"]),
    "planners_and_trackers": ("Weekly Habit & Milestone Tracker", ["Habit / Goal", "Mon", "Tue", "Wed", "Thu", "Fri", "Weekly Score"]),
    "lists": ("Prioritized Action & Resource Checklist", ["Item Name", "Category", "Priority", "Owner", "Due Date", "Completed"]),
    "budgets": ("Zero-Based Department Budget", ["Line Item", "Allocated", "Spent", "Remaining", "% Used", "Variance"]),
    "charts": ("Multi-Series Performance Dashboard", ["Period", "Series A", "Series B", "Series C", "Total", "Growth %"]),
    "calendars": ("Monthly Content & Event Schedule", ["Date", "Day", "Event Title", "Channel", "Owner", "Status"]),
    "inventory": ("Warehouse Stock & Reorder Log", ["SKU", "Item Description", "In Stock", "Reorder Level", "Unit Cost", "Total Value"]),
    "accounting": ("General Ledger & Trial Balance", ["Account Code", "Account Name", "Debit", "Credit", "Net Balance", "Type"]),
    "projects": ("Project Phase & Deliverable Tracker", ["Task ID", "Deliverable", "Lead", "Start Date", "End Date", "% Complete"]),
    "task_management": ("Sprint Backlog & Kanban Matrix", ["Task", "Sprint", "Priority", "Est. Hours", "Actual Hours", "Stage"]),
    "schedules": ("Weekly Shift & Coverage Roster", ["Employee", "Role", "Mon-Tue", "Wed-Thu", "Fri-Sat", "Total Hours"]),
    "asset_tracking": ("IT & Equipment Depreciation Register", ["Asset Tag", "Equipment", "Purchase Cost", "Useful Life", "Annual Depr.", "Book Value"]),
    "education": ("Course Gradebook & GPA Calculator", ["Student / Module", "Assignments", "Midterm", "Final Exam", "Weighted Avg", "Grade"]),
    "attendance": ("Monthly Attendance & Leave Summary", ["Name", "Days Present", "Sick Leave", "PTO", "Unexcused", "Attendance %"]),
    "health": ("Daily Vitals & Wellness Log", ["Date", "Sleep (Hrs)", "Water (oz)", "Steps", "Energy (1-10)", "Notes"]),
    "fitness": ("Progressive Overload Workout Log", ["Exercise", "Sets", "Reps", "Weight (lbs)", "Volume", "PR Target"]),
    "investing": ("Dividend & Portfolio Allocation Tracker", ["Ticker", "Shares", "Avg Cost", "Current Price", "Market Value", "Annual Div"]),
    "data_analysis": ("KPI Cohort & Statistical Summary", ["Segment", "Sample Size", "Mean", "Median", "Conversion %", "YoY Lift"]),
    "finance": ("Loan Amortization & Cash Flow Model", ["Month", "Beginning Bal", "Payment", "Principal", "Interest", "Ending Bal"]),
}

def build_workbook(cat_id, style_idx, style):
    wb = openpyxl.Workbook()
    ws = wb.active
    title, headers = CATEGORY_SPECS[cat_id]
    ws.title = "Template"

    header_fill = PatternFill(start_color=style["primary"], end_color=style["primary"], fill_type="solid")
    accent_fill = PatternFill(start_color=style["accent"], end_color=style["accent"], fill_type="solid")
    white_font = Font(name=style["font"], size=11, bold=True, color="FFFFFF")
    title_font = Font(name=style["font"], size=16, bold=True, color=style["primary"])
    body_font = Font(name=style["font"], size=10, color="111827")
    thin_border = Border(bottom=Side(style="thin", color="D1D5DB"))

    ws["A1"] = f"{title} ({style['name'].replace('_', ' ').title()})"
    ws["A1"].font = title_font
    ws.row_dimensions[1].height = 28

    start_row = 4 if style["layout"] == "kpi_cards" else 3
    if style["layout"] == "kpi_cards":
        ws["A2"] = "Total Summary:"
        ws["B2"] = "=SUM(E5:E12)"
        ws["B2"].font = Font(name=style["font"], size=12, bold=True, color=style["primary"])
        ws["A2"].fill = accent_fill
        ws["B2"].fill = accent_fill

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 18

    for r in range(start_row + 1, start_row + 9):
        idx = r - start_row
        ws.cell(row=r, column=1, value=f"Sample Entry {idx}").font = body_font
        ws.cell(row=r, column=2, value=100 * idx).font = body_font
        ws.cell(row=r, column=3, value=85 * idx).font = body_font
        ws.cell(row=r, column=4, value=f"=B{r}-C{r}").font = body_font
        ws.cell(row=r, column=5, value=f"=B{r}+C{r}").font = body_font
        ws.cell(row=r, column=6, value="Active").font = body_font
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = thin_border
            if idx % 2 == 0:
                ws.cell(row=r, column=c).fill = accent_fill

    total_row = start_row + 9
    ws.cell(row=total_row, column=1, value="TOTAL").font = Font(name=style["font"], bold=True)
    for c in range(2, 6):
        col_ltr = openpyxl.utils.get_column_letter(c)
        c_cell = ws.cell(row=total_row, column=c, value=f"=SUM({col_ltr}{start_row+1}:{col_ltr}{total_row-1})")
        c_cell.font = Font(name=style["font"], bold=True)
        c_cell.fill = accent_fill

    if cat_id == "charts" or style_idx % 3 == 0:
        chart = BarChart() if style_idx % 2 == 0 else LineChart()
        chart.title = f"{title} Overview"
        data = Reference(ws, min_col=2, min_row=start_row, max_col=3, max_row=total_row - 1)
        cats = Reference(ws, min_col=1, min_row=start_row + 1, max_row=total_row - 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        ws.add_chart(chart, f"A{total_row + 2}")

    out_path = Path(f"templates/{cat_id}/{style_idx+1:02d}_{style['name']}.xlsx")
    wb.save(out_path)

for cat in CATEGORY_SPECS:
    for idx, st in enumerate(STYLES):
        build_workbook(cat, idx, st)

print("Generated 300 unique .xlsx templates.")
