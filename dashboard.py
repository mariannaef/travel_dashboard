cat << 'EOF' > /home/claude/build_expense_tracker.py
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.series import DataPoint

wb = Workbook()

# ── Color palette ──────────────────────────────────────────────────────────
NAVY       = "1F4E79"
MED_BLUE   = "2E75B6"
LIGHT_BLUE = "D6E4F0"
ACCENT     = "ED7D31"
GREEN      = "375623"
GREEN_FILL = "E2EFDA"
RED_FILL   = "FCE4D6"
WHITE      = "FFFFFF"
GRAY       = "F2F2F2"
DARK_GRAY  = "595959"
YELLOW     = "FFF2CC"

def hdr_style(cell, bg=NAVY, fg=WHITE, sz=11, bold=True, center=True):
    cell.font = Font(bold=bold, color=fg, name="Arial", size=sz)
    cell.fill = PatternFill("solid", start_color=bg)
    if center:
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    else:
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

def thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def money_fmt(): return '$#,##0.00'
def pct_fmt():   return '0.0%'

# ══════════════════════════════════════════════════════════════════════════
# SHEET 1 — Config (hidden)
# ══════════════════════════════════════════════════════════════════════════
cfg = wb.active
cfg.title = "Config"

sports   = ["Basketball", "Football", "Soccer", "Baseball", "Softball",
            "Swimming", "Track & Field", "Tennis", "Volleyball", "Golf"]
coaches  = ["Coach Smith", "Coach Johnson", "Coach Williams", "Coach Brown",
            "Coach Davis", "Coach Miller", "Coach Wilson", "Coach Moore"]
exp_types = ["Recruiting", "Travel", "Meals", "Lodging", "Equipment",
             "Entry Fees", "Officials", "Uniforms", "Medical", "Other"]
pay_types  = ["Credit Card", "Check", "Cash", "ACH", "Reimbursement"]

cfg["A1"].value = "Sports"; hdr_style(cfg["A1"], bg=MED_BLUE)
cfg["B1"].value = "Coaches"; hdr_style(cfg["B1"], bg=MED_BLUE)
cfg["C1"].value = "Expense Types"; hdr_style(cfg["C1"], bg=MED_BLUE)
cfg["D1"].value = "Payment Types"; hdr_style(cfg["D1"], bg=MED_BLUE)

for i, v in enumerate(sports,   2): cfg.cell(i,1,v)
for i, v in enumerate(coaches,  2): cfg.cell(i,2,v)
for i, v in enumerate(exp_types,2): cfg.cell(i,3,v)
for i, v in enumerate(pay_types,2): cfg.cell(i,4,v)

for col in "ABCD": cfg.column_dimensions[col].width = 18
cfg.sheet_state = "hidden"

# ══════════════════════════════════════════════════════════════════════════
# SHEET 2 — Raw Data
# ══════════════════════════════════════════════════════════════════════════
raw = wb.create_sheet("Raw Data")

cols = ["Report ID", "Report Name", "Sport", "Coach Name",
        "Recruiting (Y/N)", "Transaction Date", "Receipt (Y/N)",
        "Expense Type", "Vendor Details", "Payment Type", "Approved Amount",
        "⚠ Duplicate?"]
widths = [14, 24, 16, 18, 16, 16, 14, 16, 22, 16, 16, 14]

for ci, (h, w) in enumerate(zip(cols, widths), 1):
    c = raw.cell(1, ci, h)
    hdr_style(c)
    raw.column_dimensions[get_column_letter(ci)].width = w

# Instructions banner
raw.insert_rows(1)
raw.merge_cells("A1:L1")
banner = raw["A1"]
banner.value = ("⬇  PASTE DOWNLOADED EXPENSE REPORTS STARTING AT ROW 3  |  "
                "Fill Sport, Coach Name & Report Name after pasting  |  "
                "Column L auto-flags duplicate Report IDs")
banner.font = Font(bold=True, color=NAVY, name="Arial", size=10)
banner.fill = PatternFill("solid", start_color=YELLOW)
banner.alignment = Alignment(horizontal="center", vertical="center")
raw.row_dimensions[1].height = 24

# Data rows 3–502 (500 rows of room)
MAX_ROW = 502
for r in range(3, MAX_ROW + 1):
    # Duplicate check in col L (col 12)
    dup_cell = raw.cell(r, 12)
    dup_cell.value = (f'=IF(A{r}="","",IF(COUNTIF($A$3:$A{r-1},A{r})>0,"⚠ DUPLICATE","OK"))'
                      if r > 3 else f'=IF(A{r}="","","OK")')
    dup_cell.font = Font(name="Arial", size=10)
    dup_cell.alignment = Alignment(horizontal="center")

    # Conditional-style: flag fill on duplicate col only (via formula-driven value)
    for ci in range(1, 13):
        raw.cell(r, ci).border = thin_border()
        if ci != 12:
            raw.cell(r, ci).font = Font(name="Arial", size=10)

# Dropdowns via data validation
def dv(formula, sqref):
    d = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
    d.error = "Please select from the list"
    d.errorTitle = "Invalid entry"
    d.prompt = "Select from list"
    d.promptTitle = "Options"
    raw.add_data_validation(d)
    d.sqref = sqref
    return d

dv("Config!$A$2:$A$11",  f"C3:C{MAX_ROW}")   # Sport
dv("Config!$B$2:$B$9",   f"D3:D{MAX_ROW}")   # Coach
dv('"Y,N"',              f"E3:E{MAX_ROW}")    # Recruiting
dv('"Y,N"',              f"G3:G{MAX_ROW}")    # Receipt
dv("Config!$C$2:$C$11",  f"H3:H{MAX_ROW}")   # Expense Type
dv("Config!$D$2:$D$5",   f"J3:J{MAX_ROW}")   # Payment Type

# Excel Table
tbl = Table(displayName="ExpenseData", ref=f"A2:L{MAX_ROW}")
tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2",
                                    showRowStripes=True,
                                    showFirstColumn=False)
raw.add_table(tbl)

raw.freeze_panes = "A3"

# ══════════════════════════════════════════════════════════════════════════
# SHEET 3 — Dashboard
# ══════════════════════════════════════════════════════════════════════════
dash = wb.create_sheet("Dashboard")

# Title
dash.merge_cells("A1:N1")
t = dash["A1"]
t.value = "ATHLETIC EXPENSE REPORT DASHBOARD"
t.font = Font(bold=True, color=WHITE, name="Arial", size=16)
t.fill = PatternFill("solid", start_color=NAVY)
t.alignment = Alignment(horizontal="center", vertical="center")
dash.row_dimensions[1].height = 36

# ── KPI Section ────────────────────────────────────────────────────────────
dash.merge_cells("A3:C3")
kpi_hdr = dash["A3"]
kpi_hdr.value = "KEY METRICS"
hdr_style(kpi_hdr, bg=MED_BLUE, sz=12)
dash.row_dimensions[3].height = 22

kpis = [
    ("Total Approved Spend",     "=IFERROR(SUMIF('Raw Data'!C:C,\"<>\",\"Raw Data\"!K:K),0)",  "=IFERROR(SUM('Raw Data'!K3:K502),0)"),
    ("Total Recruiting Spend",   None,  "=IFERROR(SUMIFS('Raw Data'!K3:K502,'Raw Data'!E3:E502,\"Y\"),0)"),
    ("Recruiting % of Total",    None,  "=IFERROR(B6/B5,0)"),
    ("# of Reports",             None,  "=IFERROR(COUNTA('Raw Data'!A3:A502),0)"),
    ("# Duplicate Flags",        None,  "=IFERROR(COUNTIF('Raw Data'!L3:L502,\"⚠ DUPLICATE\"),0)"),
]

kpi_labels = [
    "Total Approved Spend",
    "Total Recruiting Spend",
    "Recruiting % of Total",
    "# of Reports",
    "⚠ Duplicate Flags"
]
kpi_formulas = [
    "=IFERROR(SUM('Raw Data'!K3:K502),0)",
    "=IFERROR(SUMIFS('Raw Data'!K3:K502,'Raw Data'!E3:E502,\"Y\"),0)",
    "=IFERROR(B5/B4,0)",
    "=IFERROR(COUNTA('Raw Data'!A3:A502),0)",
    "=IFERROR(COUNTIF('Raw Data'!L3:L502,\"⚠ DUPLICATE\"),0)",
]
kpi_fmts = [money_fmt(), money_fmt(), pct_fmt(), "0", "0"]

for i, (lbl, fml, fmt) in enumerate(zip(kpi_labels, kpi_formulas, kpi_fmts)):
    r = 4 + i
    lc = dash.cell(r, 1, lbl)
    lc.font = Font(name="Arial", size=10, bold=True, color=DARK_GRAY)
    lc.fill = PatternFill("solid", start_color=LIGHT_BLUE)
    lc.border = thin_border()
    lc.alignment = Alignment(horizontal="left", vertical="center")

    vc = dash.cell(r, 2, fml)
    vc.number_format = fmt
    vc.font = Font(name="Arial", size=11, bold=True, color=NAVY)
    vc.fill = PatternFill("solid", start_color=WHITE)
    vc.border = thin_border()
    vc.alignment = Alignment(horizontal="center", vertical="center")

    dash.merge_cells(f"A{r}:A{r}")

dash.column_dimensions["A"].width = 26
dash.column_dimensions["B"].width = 20

# ── Sport Summary Table ────────────────────────────────────────────────────
dash.merge_cells("D3:H3")
hdr_style(dash["D3"], bg=MED_BLUE, sz=12)
dash["D3"].value = "EXPENSES BY SPORT"

sport_tbl_headers = ["Sport", "Total Spend", "Recruiting", "Non-Recruiting", "Recruiting %"]
sport_tbl_widths  = [18, 16, 16, 16, 14]
for ci, (h, w) in enumerate(zip(sport_tbl_headers, sport_tbl_widths), 4):
    c = dash.cell(4, ci, h)
    hdr_style(c, bg=NAVY, sz=10)
    dash.column_dimensions[get_column_letter(ci)].width = w

for i, sport in enumerate(sports, start=5):
    r = i
    sc = dash.cell(r, 4, sport)
    sc.font = Font(name="Arial", size=10, bold=True)
    sc.border = thin_border()
    sc.fill = PatternFill("solid", start_color=GRAY if i % 2 == 0 else WHITE)

    total_f = f"=IFERROR(SUMIF('Raw Data'!C3:C502,D{r},'Raw Data'!K3:K502),0)"
    rec_f   = f"=IFERROR(SUMIFS('Raw Data'!K3:K502,'Raw Data'!C3:C502,D{r},'Raw Data'!E3:E502,\"Y\"),0)"
    non_f   = f"=IFERROR(E{r}-F{r},0)"
    pct_f   = f"=IFERROR(F{r}/E{r},0)"

    for ci, (fml, fmt) in enumerate(zip([total_f, rec_f, non_f, pct_f],
                                         [money_fmt(), money_fmt(), money_fmt(), pct_fmt()]), 5):
        c = dash.cell(r, ci, fml)
        c.number_format = fmt
        c.font = Font(name="Arial", size=10)
        c.border = thin_border()
        c.fill = PatternFill("solid", start_color=GRAY if i % 2 == 0 else WHITE)
        c.alignment = Alignment(horizontal="center")

# Grand total row
gt = len(sports) + 5
for ci, (lbl_or_fml, fmt) in enumerate(zip(
        ["TOTAL",
         f"=SUM(E5:E{gt-1})", f"=SUM(F5:F{gt-1})",
         f"=SUM(G5:G{gt-1})", f"=IFERROR(F{gt}/E{gt},0)"],
        ["", money_fmt(), money_fmt(), money_fmt(), pct_fmt()]), 4):
    c = dash.cell(gt, ci, lbl_or_fml)
    c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=NAVY)
    c.border = thin_border()
    c.number_format = fmt
    c.alignment = Alignment(horizontal="center" if ci > 4 else "left", vertical="center")

# ── Coach Comparison Table ────────────────────────────────────────────────
coach_start_row = gt + 2
dash.merge_cells(f"D{coach_start_row}:H{coach_start_row}")
hdr_style(dash[f"D{coach_start_row}"], bg=MED_BLUE, sz=12)
dash[f"D{coach_start_row}"].value = "COACH SPEND COMPARISON"

coach_hdrs = ["Coach Name", "Total Spend", "Recruiting", "Non-Recruiting", "Recruiting %"]
for ci, h in enumerate(coach_hdrs, 4):
    hdr_style(dash.cell(coach_start_row + 1, ci, h), bg=NAVY, sz=10)

for i, coach in enumerate(coaches, start=coach_start_row + 2):
    fill_clr = GRAY if i % 2 == 0 else WHITE
    cc = dash.cell(i, 4, coach)
    cc.font = Font(name="Arial", size=10, bold=True)
    cc.border = thin_border()
    cc.fill = PatternFill("solid", start_color=fill_clr)

    t_f   = f"=IFERROR(SUMIF('Raw Data'!D3:D502,D{i},'Raw Data'!K3:K502),0)"
    r_f   = f"=IFERROR(SUMIFS('Raw Data'!K3:K502,'Raw Data'!D3:D502,D{i},'Raw Data'!E3:E502,\"Y\"),0)"
    nr_f  = f"=IFERROR(E{i}-F{i},0)"
    pc_f  = f"=IFERROR(F{i}/E{i},0)"

    for ci2, (fml, fmt) in enumerate(zip([t_f, r_f, nr_f, pc_f],
                                          [money_fmt(), money_fmt(), money_fmt(), pct_fmt()]), 5):
        c = dash.cell(i, ci2, fml)
        c.number_format = fmt
        c.font = Font(name="Arial", size=10)
        c.border = thin_border()
        c.fill = PatternFill("solid", start_color=fill_clr)
        c.alignment = Alignment(horizontal="center")

# Coach grand total
cgt = coach_start_row + 2 + len(coaches)
for ci, (lbl_or_fml, fmt) in enumerate(zip(
        ["TOTAL",
         f"=SUM(E{coach_start_row+2}:E{cgt-1})",
         f"=SUM(F{coach_start_row+2}:F{cgt-1})",
         f"=SUM(G{coach_start_row+2}:G{cgt-1})",
         f"=IFERROR(F{cgt}/E{cgt},0)"],
        ["", money_fmt(), money_fmt(), money_fmt(), pct_fmt()]), 4):
    c = dash.cell(cgt, ci, lbl_or_fml)
    c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=NAVY)
    c.border = thin_border()
    c.number_format = fmt
    c.alignment = Alignment(horizontal="center" if ci > 4 else "left", vertical="center")

# ── Expense Type Breakdown Table ───────────────────────────────────────────
etype_start = cgt + 2
dash.merge_cells(f"D{etype_start}:H{etype_start}")
hdr_style(dash[f"D{etype_start}"], bg=MED_BLUE, sz=12)
dash[f"D{etype_start}"].value = "EXPENSE TYPE BREAKDOWN"

for ci, h in enumerate(["Expense Type", "Total Spend", "% of Total"], 4):
    hdr_style(dash.cell(etype_start + 1, ci, h), bg=NAVY, sz=10)

for i, et in enumerate(exp_types, start=etype_start + 2):
    fill_clr = GRAY if i % 2 == 0 else WHITE
    ec = dash.cell(i, 4, et)
    ec.font = Font(name="Arial", size=10, bold=True)
    ec.border = thin_border()
    ec.fill = PatternFill("solid", start_color=fill_clr)

    t_f  = f"=IFERROR(SUMIF('Raw Data'!H3:H502,D{i},'Raw Data'!K3:K502),0)"
    p_f  = f"=IFERROR(E{i}/B4,0)"

    for ci2, (fml, fmt) in enumerate(zip([t_f, p_f], [money_fmt(), pct_fmt()]), 5):
        c = dash.cell(i, ci2, fml)
        c.number_format = fmt
        c.font = Font(name="Arial", size=10)
        c.border = thin_border()
        c.fill = PatternFill("solid", start_color=fill_clr)
        c.alignment = Alignment(horizontal="center")

# Expense type grand total
etgt = etype_start + 2 + len(exp_types)
for ci, (v, fmt) in enumerate(zip(
        ["TOTAL", f"=SUM(E{etype_start+2}:E{etgt-1})", "100.0%"],
        ["", money_fmt(), pct_fmt()]), 4):
    c = dash.cell(etgt, ci, v)
    c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=NAVY)
    c.border = thin_border()
    c.number_format = fmt
    c.alignment = Alignment(horizontal="center" if ci > 4 else "left", vertical="center")

# ── Instructions panel ─────────────────────────────────────────────────────
instr_col = 10  # column J
dash.merge_cells(f"J3:N3")
hdr_style(dash[f"J3"], bg=ACCENT, sz=12)
dash["J3"].value = "HOW TO USE THIS FILE"

instructions = [
    ("1. Paste Data",         "Go to 'Raw Data' tab. Paste your downloaded expense report starting at row 3."),
    ("2. Fill Key Fields",    "After pasting, use the dropdowns in columns C (Sport), D (Coach), E (Recruiting Y/N), H (Expense Type) to categorize each row."),
    ("3. Check Duplicates",   "Column L auto-detects duplicate Report IDs. Resolve any ⚠ DUPLICATE flags before relying on dashboard totals."),
    ("4. Refresh Dashboard",  "All dashboard tables update automatically via SUMIF formulas — no manual refresh needed."),
    ("5. Filter by Sport",    "Use Excel's AutoFilter on the Raw Data tab to review a single sport, or add a Slicer via Insert > Slicer if using a PivotTable."),
    ("6. Add Sports/Coaches", "Unhide the Config tab to add new sports, coaches, or expense types to the dropdown lists."),
]

for i, (title, detail) in enumerate(instructions, start=4):
    r = i + 3  # offset
    tc = dash.cell(r, instr_col, f"  {title}")
    tc.font = Font(name="Arial", size=10, bold=True, color=NAVY)
    tc.fill = PatternFill("solid", start_color=LIGHT_BLUE)
    tc.border = thin_border()
    tc.alignment = Alignment(horizontal="left", vertical="center")
    dash.merge_cells(f"{get_column_letter(instr_col)}{r}:{get_column_letter(instr_col+1)}{r}")

    dc = dash.cell(r, instr_col + 2, f"  {detail}")
    dc.font = Font(name="Arial", size=9, color=DARK_GRAY)
    dc.fill = PatternFill("solid", start_color=WHITE)
    dc.border = thin_border()
    dc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    dash.merge_cells(f"{get_column_letter(instr_col+2)}{r}:{get_column_letter(instr_col+4)}{r}")
    dash.row_dimensions[r].height = 36

for col_letter, width in zip("JKLMN", [16, 16, 20, 16, 14]):
    dash.column_dimensions[col_letter].width = width

dash.freeze_panes = "A2"
dash.sheet_view.showGridLines = False

# ── Tab colors ─────────────────────────────────────────────────────────────
raw.sheet_properties.tabColor  = "2E75B6"
dash.sheet_properties.tabColor = "ED7D31"
cfg.sheet_properties.tabColor  = "595959"

# move Dashboard to front
wb.move_sheet("Dashboard", offset=-2)

wb.save("/mnt/user-data/outputs/athletic_expense_tracker.xlsx")
print("Done")
EOF
python /home/claude/build_expense_tracker.py