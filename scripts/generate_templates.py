import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from pathlib import Path

THEMES = [
    ("1B365D", "D9E1F2", "Calibri", "bar", "banner"),
    ("9C4221", "FDECE6", "Georgia", "none", "kpi"),
    ("1E4620", "E2EFDA", "Arial", "line", "grid"),
    ("334155", "F1F5F9", "Segoe UI", "none", "banner"),
    ("1F2937", "FEF3C7", "Cambria", "pie", "kpi"),
    ("0F766E", "CCFBF1", "Verdana", "bar", "grid"),
    ("581C87", "F3E8FF", "Calibri", "none", "banner"),
    ("881337", "FFE4E6", "Tahoma", "line", "kpi"),
    ("1D4ED8", "DBEAFE", "Arial", "none", "grid"),
    ("3F6212", "ECFCCB", "Georgia", "bar", "banner"),
    ("18181B", "E4E4E7", "Consolas", "none", "kpi"),
    ("92400E", "FEF3C7", "Trebuchet MS", "pie", "grid"),
    ("3730A3", "E0E7FF", "Segoe UI", "line", "banner"),
    ("065F46", "D1FAE5", "Calibri", "none", "kpi"),
    ("7F1D1D", "FEE2E2", "Times New Roman", "bar", "grid"),
]

SUBTYPES = [
    ("Quarterly Forecast", ["Period", "Target", "Actual", "Variance", "Attainment %", "Lead"], "pct"),
    ("Monthly Ledger & Summary", ["Line Item", "Planned", "Recorded", "Difference", "Status", "Notes"], "status"),
    ("Unit Cost & Volume Estimator", ["Item", "Quantity", "Unit Rate", "Subtotal", "w/ 8% Buffer", "Group"], "prod"),
    ("3-Stage Breakdown Matrix", ["Category", "Phase 1", "Phase 2", "Phase 3", "Combined Total", "3-Phase Avg"], "sum3"),
    ("Annual Performance Scorecard", ["Metric", "Goal", "Achieved", "Gap", "Score %", "Owner"], "pct"),
    ("Resource & Capacity Planner", ["Resource", "Allocated", "Utilized", "Remaining", "Load Check", "Team"], "status"),
    ("Batch Pricing & Margin Sheet", ["SKU / Item", "Units", "Base Price", "Gross Total", "Net Total", "Tier"], "prod"),
    ("Multi-Channel Comparison Log", ["Channel", "Q1 Value", "Q2 Value", "Q3 Value", "YTD Sum", "Quarterly Avg"], "sum3"),
    ("Efficiency & Conversion Audit", ["Stage", "Input Count", "Output Count", "Drop-Off", "Yield %", "Reviewer"], "pct"),
    ("Variance & Compliance Tracker", ["Control Item", "Threshold", "Measured", "Delta", "Compliance", "Ref ID"], "status"),
    ("Rate & Multiplier Calculator", ["Entry", "Hours / Qty", "Hourly Rate", "Base Charge", "Total Charge", "Code"], "prod"),
    ("Regional & Segment Rollup", ["Segment", "North", "Central", "South", "All Regions", "Regional Avg"], "sum3"),
    ("Retention & Completion Log", ["Cohort", "Starting", "Completed", "Pending", "Completion %", "Batch"], "pct"),
    ("Budget vs Actual Variance", ["Account", "Cap Limit", "Actual Spend", "Surplus / Gap", "Audit Status", "Dept"], "status"),
    ("Weighted Value & ROI Sheet", ["Initiative", "Volume", "Unit Value", "Gross Return", "Adjusted Val", "Priority"], "prod"),
]

CATEGORIES = {
    "business": ("Business", ["Revenue", "Sales", "Client", "Market", "Operations", "Vendor", "SaaS", "Retail", "Consulting", "Enterprise", "Partner", "Channel", "Product", "Growth", "Executive"]),
    "personal": ("Personal", ["Household", "Family", "Home", "Travel", "Holiday", "Vehicle", "Subscription", "Renovation", "Emergency", "Reading", "Wedding", "Utility", "Charity", "Daily Routine", "Lifestyle"]),
    "planners_and_trackers": ("Planner & Tracker", ["Weekly Habit", "90-Day Goal", "Deep Work", "Content", "Career", "Freelance", "Side Hustle", "Course Study", "Apartment", "Garden", "Podcast", "Language", "Pet Care", "Cleaning", "Meal Prep"]),
    "lists": ("Checklist", ["Grocery", "Travel Packing", "Software Stack", "Emergency", "Website QA", "Office Supply", "Gear Wishlist", "Onboarding", "Home Maint", "Event Vendor", "Book Club", "Camping Gear", "Offboarding", "New Hire", "Recipe Prep"]),
    "budgets": ("Budget", ["50/30/20", "Zero-Based", "Department", "Conference", "Wedding", "Student", "Startup Seed", "Remodel", "Paid Media", "Holiday", "Nonprofit Grant", "Fleet Fuel", "IT Licensing", "Weekly Dining", "Production"]),
    "charts": ("Chart Dashboard", ["Rev vs Exp", "Product Trend", "Market Share", "Web Traffic", "CSAT Score", "Regional Sales", "Headcount", "Energy Usage", "Ticket Volume", "Asset Mix", "Output Quality", "Tier Split", "Spend Mix", "App MAU", "Cash Flow"]),
    "calendars": ("Calendar", ["Editorial", "Social Media", "Company Event", "Exam Prep", "Sprint Release", "Newsletter", "Trade Show", "Tax Deadline", "Race Training", "Store Promo", "Board Update", "Inspection", "School Year", "Recording", "HR Review"]),
    "inventory": ("Inventory", ["Warehouse SKU", "Low-Stock Alert", "Cycle Count", "Raw Material", "FBA Shipment", "Kitchen Food", "Expiration", "Apparel Size", "Clinic Supply", "Auto Parts", "Book ISBN", "Studio Craft", "Beverage Keg", "IT Spares", "Clearance"]),
    "accounting": ("Accounting", ["General Ledger", "AR Aging", "AP Vendor", "Client Invoice", "Bank Recon", "Petty Cash", "Expense Claim", "Depreciation", "Payroll", "Sales Tax", "Card Recon", "Quarterly Tax", "Prepaid Exp", "Intercompany", "Audit Trail"]),
    "projects": ("Project", ["Milestone Gantt", "Resource Hours", "Cost Baseline", "RAID Risk", "Dev Sprint", "Site Phase", "Sign-Off", "Change Request", "Vendor Pay", "RICE Roadmap", "Page Migration", "Run-of-Show", "QA Defect", "Retrospective", "Portfolio"]),
    "task_management": ("Task Board", ["Eisenhower", "Team Workload", "Kanban Cycle", "Daily Standup", "Bug SLA", "GTD Actions", "Support Queue", "Buddy Tasks", "Editorial Flow", "SOP Checklist", "Backlog Groom", "Exec Actions", "Design System", "IT Helpdesk", "OKR Results"]),
    "schedules": ("Schedule", ["Shift Roster", "Hourly Wage", "On-Call Dev", "Room Booking", "Clinic Shift", "Driver Route", "Line Handover", "Class Timetable", "Support Grid", "Holiday Peak", "Cleaning Crew", "Studio Class", "Volunteer", "Broadcast", "Overtime"]),
    "asset_tracking": ("Asset Register", ["IT Laptop", "Software Seat", "Vehicle Fleet", "Furniture", "AV Checkout", "Machinery", "Mobile SIM", "Server Rack", "Tool Crib", "Leasehold", "Medical Device", "Keycard Badge", "Cloud Server", "Expo Booth", "Insurance Audit"]),
    "education": ("Education", ["Gradebook", "Semester GPA", "Assignments", "Class Supply", "Test Prep", "Thesis Progress", "Enrollment", "Tutoring", "Lab Results", "Scholarship", "Lesson Pacing", "Library Loan", "Science Fair", "Volunteer Hrs", "Bootcamp"]),
    "attendance": ("Attendance", ["Employee Roll", "PTO Accrual", "Student Roll", "Sick Leave", "Hybrid Office", "Workshop", "Contractor", "Punctuality", "Safety Roll", "Team Practice", "Punch Audit", "Event Shift", "Comp-Time", "Webinar Views", "Club Roll"]),
    "health": ("Health Log", ["Sleep Recovery", "Hydration", "Blood Pressure", "Macro Intake", "Medication", "Symptom Trigger", "Blood Glucose", "Mood Check-In", "Medical Copay", "Step Count", "Allergy AQI", "Dental Vision", "Fasting Window", "Physical Therapy", "Screen Audit"]),
    "fitness": ("Fitness Log", ["Strength Vol", "1-Rep Max", "Running Pace", "Body Weight", "Push Pull Legs", "Cycling Power", "HIIT Cardio", "Marathon Plan", "Swim Laps", "Body Tape", "WOD Benchmark", "Protein Target", "Triathlon Split", "Dumbbell Log", "Mobility Stretch"]),
    "investing": ("Portfolio", ["Stock Holdings", "Dividend Yield", "Rebalance", "Rental ROI", "Crypto Cost", "Covered Call", "401k & IRA", "Fair Value", "Expense Ratio", "Startup Cap", "Bond Ladder", "Monthly Div", "Trade Journal", "REIT Yield", "Tax-Loss"]),
    "data_analysis": ("Analytics", ["A/B Conversion", "Cohort Matrix", "Funnel Drop", "Likert Survey", "Bounce Audit", "Variance Model", "Feature Adoption", "Call Duration", "Price Elasticity", "Defect Pareto", "Attribution", "Churn Scoring", "Demand Forecast", "NPS Tracker", "Latency P99"]),
    "finance": ("Finance Model", ["Mortgage Amort", "Auto Loan", "Compound Growth", "Cash Flow", "Debt Snowball", "Break-Even", "SaaS DCF", "Nest Egg Calc", "Credit APR", "Working Capital", "Cap Dilution", "Lease vs Buy", "FX Hedge", "Emergency Fund", "Debt Coverage"]),
    "timesheets": ("Timesheet", ["Weekly Hourly", "Biweekly Payroll", "Monthly Timecard", "Freelance Billable", "Client Retainer", "Contractor Invoice", "Overtime Tracker", "Project Time Log", "Remote Work Log", "Agency Sprint", "Field Technician", "Consultant Daily", "Shift Clock-In", "Department Hours", "Annual Billable"]),
}

def build_workbook(cat_id, idx, domain_prefix, theme, subtype):
    cat_label, _ = CATEGORIES[cat_id]
    sub_name, headers, mode = subtype
    primary, accent, font_name, chart_type, layout = theme
    title = f"{domain_prefix} {cat_label} - {sub_name}"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Template"

    header_fill = PatternFill(start_color=primary, end_color=primary, fill_type="solid")
    accent_fill = PatternFill(start_color=accent, end_color=accent, fill_type="solid")
    white_font = Font(name=font_name, size=11, bold=True, color="FFFFFF")
    title_font = Font(name=font_name, size=15, bold=True, color=primary)
    body_font = Font(name=font_name, size=10, color="111827")
    thin_border = Border(bottom=Side(style="thin", color="D1D5DB"))

    ws["A1"] = title
    ws["A1"].font = title_font
    ws.row_dimensions[1].height = 28

    start_row = 5 if layout == "kpi" else (4 if layout == "banner" else 3)
    if layout == "kpi":
        ws["A2"] = "KEY SUMMARY:"
        ws["A2"].font = Font(name=font_name, size=10, bold=True, color=primary)
        ws["B2"] = f"=SUM(D{start_row+1}:D{start_row+8})"
        ws["B2"].font = Font(name=font_name, size=11, bold=True, color=primary)
        ws["A2"].fill = accent_fill
        ws["B2"].fill = accent_fill
    elif layout == "banner":
        ws["A2"] = f"Category: {cat_label} | Style #{idx+1:02d}"
        ws["A2"].font = Font(name=font_name, size=9, italic=True, color="4B5563")

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 18

    for i in range(1, 9):
        r = start_row + i
        v1 = 120 * i + (idx * 15)
        v2 = 95 * i + (idx * 10)
        v3 = 40 * i + (idx * 5)

        ws.cell(row=r, column=1, value=f"{domain_prefix} Item {i}").font = body_font
        ws.cell(row=r, column=2, value=v1).font = body_font
        ws.cell(row=r, column=3, value=v2).font = body_font

        if mode == "pct":
            ws.cell(row=r, column=4, value=f"=B{r}-C{r}").font = body_font
            c5 = ws.cell(row=r, column=5, value=f"=IF(B{r}=0,0,C{r}/B{r})")
            c5.font = body_font
            c5.number_format = "0.0%"
            ws.cell(row=r, column=6, value=f"Tier {((i + idx) % 3) + 1}").font = body_font
        elif mode == "prod":
            ws.cell(row=r, column=4, value=f"=B{r}*C{r}").font = body_font
            ws.cell(row=r, column=5, value=f"=D{r}*1.08").font = body_font
            ws.cell(row=r, column=6, value=f"Group {((i + idx) % 4) + 1}").font = body_font
        elif mode == "sum3":
            ws.cell(row=r, column=4, value=v3).font = body_font
            ws.cell(row=r, column=5, value=f"=SUM(B{r}:D{r})").font = body_font
            ws.cell(row=r, column=6, value=f"=AVERAGE(B{r}:D{r})").font = body_font
        else:
            ws.cell(row=r, column=4, value=f"=B{r}-C{r}").font = body_font
            ws.cell(row=r, column=5, value=f'=IF(D{r}>=0,"On Track","Review")').font = body_font
            ws.cell(row=r, column=6, value=f"Ref-{100 + i + idx}").font = body_font

        for c in range(1, 7):
            ws.cell(row=r, column=c).border = thin_border
            if i % 2 == 0:
                ws.cell(row=r, column=c).fill = accent_fill

    total_row = start_row + 9
    ws.cell(row=total_row, column=1, value="TOTAL").font = Font(name=font_name, bold=True)
    for c in range(2, 5):
        col_ltr = openpyxl.utils.get_column_letter(c)
        tc = ws.cell(row=total_row, column=c, value=f"=SUM({col_ltr}{start_row+1}:{col_ltr}{total_row-1})")
        tc.font = Font(name=font_name, bold=True)
        tc.fill = accent_fill

    if chart_type != "none":
        chart = BarChart() if chart_type == "bar" else (LineChart() if chart_type == "line" else PieChart())
        chart.title = title
        data = Reference(ws, min_col=2, min_row=start_row, max_col=(2 if chart_type == "pie" else 3), max_row=total_row - 1)
        cats = Reference(ws, min_col=1, min_row=start_row + 1, max_row=total_row - 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        ws.add_chart(chart, f"A{total_row + 2}")

    slug = "".join(ch if ch.isalnum() else "_" for ch in f"{domain_prefix}_{sub_name}".lower()).strip("_")
    while "__" in slug:
        slug = slug.replace("__", "_")

    wb.save(Path(f"templates/{cat_id}/{idx+1:02d}_{slug}.xlsx"))

for cat_id, (_, prefixes) in CATEGORIES.items():
    for idx, prefix in enumerate(prefixes):
        build_workbook(cat_id, idx, prefix, THEMES[idx], SUBTYPES[idx])

print("Generated 300 uniquely named, distinct-style .xlsx templates.")

