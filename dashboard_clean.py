import colorsys

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule

wb = Workbook()

# ── Color palette ──────────────────────────────────────────────────────────
NAVY       = "1F4E79"
MED_BLUE   = "2E75B6"
LIGHT_BLUE = "D6E4F0"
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

def build_shaded_palette(count):
    colors = []
    for i in range(count):
        hue = (i * 0.61803398875) % 1.0
        light = 0.88 - (0.06 if i % 2 else 0.0)
        sat = 0.33 + (0.08 if i % 3 == 0 else 0.0)
        r, g, b = colorsys.hls_to_rgb(hue, light, sat)
        colors.append(f"{int(r*255):02X}{int(g*255):02X}{int(b*255):02X}")
    return colors

# ══════════════════════════════════════════════════════════════════════════
# SHEET 1 — Config (hidden)
# ══════════════════════════════════════════════════════════════════════════
cfg = wb.active
cfg.title = "Config"

sports   = ["Men's Basketball", "Women's Basketball", "Football", "Soccer",
            "Baseball", "Softball", "Men's Track & Field", "Women's Track & Field",
            "Men's Tennis", "Women's Tennis", "Volleyball", "Men's Golf", "Women's Golf"]
pay_types  = ["Credit Card", "Check", "Cash", "ACH", "Reimbursement"]

SPORT_CFG_START_ROW = 2
SPORT_CFG_ROWS = 20
COACH_CFG_START_ROW = 2
COACH_CFG_ROWS = 30
COACH_DASH_ROWS = 30
EXP_CFG_START_ROW = 2
EXP_CFG_ROWS = 20

# Hard-code the canonical sport list here. Each sport gets a stable unique shade.
SPORT_COLOR_PALETTE = build_shaded_palette(max(len(sports), 15))
SPORT_COLOR_MAP = {
    sport_name: SPORT_COLOR_PALETTE[idx]
    for idx, sport_name in enumerate(sports)
}

cfg["A1"].value = "Sports"; hdr_style(cfg["A1"], bg=MED_BLUE)
cfg["B1"].value = "Coaches"; hdr_style(cfg["B1"], bg=MED_BLUE)
cfg["C1"].value = "Expense Types"; hdr_style(cfg["C1"], bg=MED_BLUE)
cfg["D1"].value = "Payment Types"; hdr_style(cfg["D1"], bg=MED_BLUE)

for i, v in enumerate(sports,   2): cfg.cell(i,1,v)
for i, v in enumerate(pay_types,2): cfg.cell(i,4,v)

# Auto-build unique sports from Raw Data column C into Config column A.
for i in range(SPORT_CFG_ROWS):
    cfg_r = SPORT_CFG_START_ROW + i
    prev_r = cfg_r - 1
    cfg.cell(
        cfg_r,
        1,
        f'=IFERROR(INDEX(\'Raw Data\'!$C$3:$C$502,MATCH(0,INDEX(COUNTIF($A$1:A{prev_r},\'Raw Data\'!$C$3:$C$502)+(\'Raw Data\'!$C$3:$C$502=""),0,0),0)),"")'
    )

# Auto-build unique coach names from Raw Data column D into Config column B.
for i in range(COACH_CFG_ROWS):
    cfg_r = COACH_CFG_START_ROW + i
    prev_r = cfg_r - 1
    cfg.cell(
        cfg_r,
        2,
        f'=IFERROR(INDEX(\'Raw Data\'!$D$3:$D$502,MATCH(0,INDEX(COUNTIF($B$1:B{prev_r},\'Raw Data\'!$D$3:$D$502)+(\'Raw Data\'!$D$3:$D$502=""),0,0),0)),"")'
    )

# Auto-build unique expense types from Raw Data column H into Config column C.
for i in range(EXP_CFG_ROWS):
    cfg_r = EXP_CFG_START_ROW + i
    prev_r = cfg_r - 1
    cfg.cell(
        cfg_r,
        3,
        f'=IFERROR(INDEX(\'Raw Data\'!$H$3:$H$502,MATCH(0,INDEX(COUNTIF($C$1:C{prev_r},\'Raw Data\'!$H$3:$H$502)+(\'Raw Data\'!$H$3:$H$502=""),0,0),0)),"")'
    )

for col in "ABCD": cfg.column_dimensions[col].width = 18
cfg.sheet_state = "hidden"

# ══════════════════════════════════════════════════════════════════════════
# SHEET 2 — Raw Data
# ══════════════════════════════════════════════════════════════════════════
raw = wb.create_sheet("Raw Data")

cols = ["Report ID", "Report Name", "Sport", "Coach Name",
    "Recruiting (Yes/No)", "Transaction Date", "Receipt (Yes/No)",
        "Expense Type", "Vendor Details", "Payment Type", "Approved Amount",
    "Review Notes"]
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
                "Use Column L for optional review notes")
banner.font = Font(bold=True, color=NAVY, name="Aptos Narrow", size=12)
banner.fill = PatternFill("solid", start_color=YELLOW)
banner.alignment = Alignment(horizontal="center", vertical="center")
raw.row_dimensions[1].height = 24

# Data rows 3–502 (500 rows of room)
MAX_ROW = 502
for r in range(3, MAX_ROW + 1):
    for ci in range(1, 13):
        raw.cell(r, ci).border = thin_border()
        raw.cell(r, ci).font = Font(name="Aptos Narrow", size=12)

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

dv('"Yes,No"',           f"E3:E{MAX_ROW}")    # Recruiting
dv('"Yes,No"',              f"G3:G{MAX_ROW}")    # Receipt
dv("Config!$D$2:$D$5",   f"J3:J{MAX_ROW}")   # Payment Type

# Excel Table
tbl = Table(displayName="ExpenseData", ref=f"A2:L{MAX_ROW}")
tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2",
                                    showRowStripes=False,
                                    showFirstColumn=False)
raw.add_table(tbl)

# Keep sport colors deterministic by matching explicit hard-coded sport names.
for sport_name, sport_color in SPORT_COLOR_MAP.items():
    sport_text = sport_name.replace('"', '""')
    row_fill = PatternFill(fill_type="solid", start_color=sport_color, end_color=sport_color)
    raw.conditional_formatting.add(
        f"A3:L{MAX_ROW}",
        FormulaRule(
            formula=[f'AND($C3<>"",$C3="{sport_text}")'],
            fill=row_fill,
            stopIfTrue=True,
        ),
    )

raw.freeze_panes = "A3"

# ══════════════════════════════════════════════════════════════════════════
# SHEET 3 — Dashboard
# ══════════════════════════════════════════════════════════════════════════
dash = wb.create_sheet("Dashboard")

SPEND_NAME_COL_WIDTH = 20
SPEND_VALUE_COL_WIDTH = 16
SPEND_PCT_COL_WIDTH = 14
SPEND_HEADER_ROW_HEIGHT = 22
SPEND_DATA_ROW_HEIGHT = 20

# Title
dash.merge_cells("A1:Q1")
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

kpi_labels = [
    "Total Approved Spend",
    "Total Recruiting Spend",
    "Recruiting % of Total",
    "# of Reports",
]
kpi_formulas = [
    "=IFERROR(SUM('Raw Data'!K3:K502),0)",
    "=IFERROR(SUMIFS('Raw Data'!K3:K502,'Raw Data'!E3:E502,\"Y\")+SUMIFS('Raw Data'!K3:K502,'Raw Data'!E3:E502,\"Yes\"),0)",
    "=IFERROR(B5/B4,0)",
    "=IFERROR(SUMPRODUCT(('Raw Data'!A3:A502<>\"\")/COUNTIF('Raw Data'!A3:A502,'Raw Data'!A3:A502&\"\")),0)",
]
kpi_fmts = [money_fmt(), money_fmt(), pct_fmt(), "0"]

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

# Instructions are fixed at row 3; reporting panels start after one blank row.
INSTR_START_ROW = 3
INSTR_STEP_COUNT = 6
SECTION_TOP_ROW = INSTR_START_ROW + INSTR_STEP_COUNT + 2
SECTION_HEADER_ROW = SECTION_TOP_ROW + 1
SECTION_DATA_START_ROW = SECTION_HEADER_ROW + 1

# Report names panel (A:B)
dash.merge_cells(f"A{SECTION_TOP_ROW}:B{SECTION_TOP_ROW}")
dash[f"A{SECTION_TOP_ROW}"].value = "UPLOADED REPORT NAMES"
hdr_style(dash[f"A{SECTION_TOP_ROW}"], bg=MED_BLUE, sz=11, center=False)
dash[f"A{SECTION_HEADER_ROW}"].value = "Report Name"
hdr_style(dash[f"A{SECTION_HEADER_ROW}"], bg=NAVY, sz=10, center=False)
dash[f"B{SECTION_HEADER_ROW}"].value = "Report Spend"
hdr_style(dash[f"B{SECTION_HEADER_ROW}"], bg=NAVY, sz=10)
dash.column_dimensions["A"].width = SPEND_NAME_COL_WIDTH
dash.column_dimensions["B"].width = SPEND_VALUE_COL_WIDTH

# Sport panel (D:H)
sport_col_start = 4
sport_name_col = sport_col_start
sport_total_col = sport_col_start + 1
sport_rec_col = sport_col_start + 2
sport_non_col = sport_col_start + 3
sport_pct_col = sport_col_start + 4
dash.merge_cells(f"D{SECTION_TOP_ROW}:H{SECTION_TOP_ROW}")
hdr_style(dash[f"D{SECTION_TOP_ROW}"], bg=MED_BLUE, sz=11)
dash[f"D{SECTION_TOP_ROW}"].value = "EXPENSES BY SPORT"
sport_tbl_headers = ["Sport", "Total Spend", "Recruiting", "Non-Recruiting", "Recruiting %"]
sport_tbl_widths = [SPEND_NAME_COL_WIDTH, SPEND_VALUE_COL_WIDTH, SPEND_VALUE_COL_WIDTH, SPEND_VALUE_COL_WIDTH, SPEND_PCT_COL_WIDTH]
for ci, (h, w) in enumerate(zip(sport_tbl_headers, sport_tbl_widths), sport_col_start):
    hdr_style(dash.cell(SECTION_HEADER_ROW, ci, h), bg=NAVY, sz=10)
    dash.column_dimensions[get_column_letter(ci)].width = w

# Coach panel (J:M)
coach_col_start = 10
coach_name_col = coach_col_start
coach_total_col = coach_col_start + 1
coach_pct_col = coach_col_start + 2
coach_reports_col = coach_col_start + 3
dash.merge_cells(f"J{SECTION_TOP_ROW}:M{SECTION_TOP_ROW}")
hdr_style(dash[f"J{SECTION_TOP_ROW}"], bg=MED_BLUE, sz=11)
dash[f"J{SECTION_TOP_ROW}"].value = "COACH SPEND COMPARISON"
coach_hdrs = ["Coach Name", "Total Spend", "% of School Total", "# of Reports"]
coach_col_widths = [SPEND_NAME_COL_WIDTH, SPEND_VALUE_COL_WIDTH, SPEND_PCT_COL_WIDTH, 12]
for ci, (h, w) in enumerate(zip(coach_hdrs, coach_col_widths), coach_col_start):
    hdr_style(dash.cell(SECTION_HEADER_ROW, ci, h), bg=NAVY, sz=10)
    dash.column_dimensions[get_column_letter(ci)].width = w

# Expense type panel (O:Q)
etype_col_start = 15
etype_name_col = etype_col_start
etype_total_col = etype_col_start + 1
etype_pct_col = etype_col_start + 2
dash.merge_cells(f"O{SECTION_TOP_ROW}:Q{SECTION_TOP_ROW}")
hdr_style(dash[f"O{SECTION_TOP_ROW}"], bg=MED_BLUE, sz=11)
dash[f"O{SECTION_TOP_ROW}"].value = "EXPENSE TYPE BREAKDOWN"
for ci, (h, w) in enumerate(zip(["Expense Type", "Total Spend", "% of Total"], [SPEND_NAME_COL_WIDTH, SPEND_VALUE_COL_WIDTH, SPEND_PCT_COL_WIDTH]), etype_col_start):
    hdr_style(dash.cell(SECTION_HEADER_ROW, ci, h), bg=NAVY, sz=10)
    dash.column_dimensions[get_column_letter(ci)].width = w

REPORT_LIST_ROWS = 100
for i in range(REPORT_LIST_ROWS):
    r = SECTION_DATA_START_ROW + i
    prev_r = r - 1
    row_fill = PatternFill("solid", start_color=WHITE if r % 2 else GRAY)
    name_cell = dash.cell(
        r,
        1,
        f'=IFERROR(INDEX(\'Raw Data\'!$B$3:$B$502,MATCH(0,INDEX(COUNTIF($A${SECTION_HEADER_ROW}:A{prev_r},\'Raw Data\'!$B$3:$B$502)+(\'Raw Data\'!$B$3:$B$502=""),0,0),0)),"")'
    )
    name_cell.font = Font(name="Arial", size=10, bold=True)
    name_cell.fill = row_fill
    name_cell.border = thin_border()
    name_cell.alignment = Alignment(horizontal="left", vertical="center")

    spend_cell = dash.cell(r, 2, f'=IF(A{r}="","",IFERROR(SUMIF(\'Raw Data\'!$B$3:$B$502,A{r},\'Raw Data\'!$K$3:$K$502),0))')
    spend_cell.font = Font(name="Arial", size=10)
    spend_cell.fill = row_fill
    spend_cell.border = thin_border()
    spend_cell.alignment = Alignment(horizontal="center", vertical="center")
    spend_cell.number_format = money_fmt()

for i in range(SPORT_CFG_ROWS):
    r = SECTION_DATA_START_ROW + i
    cfg_r = SPORT_CFG_START_ROW + i
    fill_clr = GRAY if r % 2 == 0 else WHITE
    sc = dash.cell(r, sport_name_col, f"=IF(Config!A{cfg_r}=\"\",\"\",Config!A{cfg_r})")
    sc.font = Font(name="Arial", size=10, bold=True)
    sc.border = thin_border()
    sc.fill = PatternFill("solid", start_color=fill_clr)

    total_f = f"=IF({get_column_letter(sport_name_col)}{r}=\"\",\"\",IFERROR(SUMIF('Raw Data'!C3:C502,{get_column_letter(sport_name_col)}{r},'Raw Data'!K3:K502),0))"
    rec_f = f"=IF({get_column_letter(sport_name_col)}{r}=\"\",\"\",IFERROR(SUMIFS('Raw Data'!K3:K502,'Raw Data'!C3:C502,{get_column_letter(sport_name_col)}{r},'Raw Data'!E3:E502,\"Y\")+SUMIFS('Raw Data'!K3:K502,'Raw Data'!C3:C502,{get_column_letter(sport_name_col)}{r},'Raw Data'!E3:E502,\"Yes\"),0))"
    non_f = f"=IF({get_column_letter(sport_name_col)}{r}=\"\",\"\",IFERROR({get_column_letter(sport_total_col)}{r}-{get_column_letter(sport_rec_col)}{r},0))"
    pct_f = f"=IF({get_column_letter(sport_name_col)}{r}=\"\",\"\",IFERROR({get_column_letter(sport_rec_col)}{r}/{get_column_letter(sport_total_col)}{r},0))"
    for ci, (fml, fmt) in enumerate(zip([total_f, rec_f, non_f, pct_f], [money_fmt(), money_fmt(), money_fmt(), pct_fmt()]), sport_total_col):
        c = dash.cell(r, ci, fml)
        c.number_format = fmt
        c.font = Font(name="Arial", size=10)
        c.border = thin_border()
        c.fill = PatternFill("solid", start_color=fill_clr)
        c.alignment = Alignment(horizontal="center")

sport_total_row = SECTION_DATA_START_ROW + SPORT_CFG_ROWS
for ci, (lbl_or_fml, fmt) in enumerate(zip(
        ["TOTAL",
         f"=SUM({get_column_letter(sport_total_col)}{SECTION_DATA_START_ROW}:{get_column_letter(sport_total_col)}{sport_total_row-1})",
         f"=SUM({get_column_letter(sport_rec_col)}{SECTION_DATA_START_ROW}:{get_column_letter(sport_rec_col)}{sport_total_row-1})",
         f"=SUM({get_column_letter(sport_non_col)}{SECTION_DATA_START_ROW}:{get_column_letter(sport_non_col)}{sport_total_row-1})",
         f"=IFERROR({get_column_letter(sport_rec_col)}{sport_total_row}/{get_column_letter(sport_total_col)}{sport_total_row},0)"],
        ["", money_fmt(), money_fmt(), money_fmt(), pct_fmt()]), sport_col_start):
    c = dash.cell(sport_total_row, ci, lbl_or_fml)
    c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=NAVY)
    c.border = thin_border()
    c.number_format = fmt
    c.alignment = Alignment(horizontal="center" if ci > sport_name_col else "left", vertical="center")

for i in range(COACH_DASH_ROWS):
    r = SECTION_DATA_START_ROW + i
    fill_clr = GRAY if r % 2 == 0 else WHITE
    cc = dash.cell(
        r,
        coach_name_col,
        f"=IFERROR(INDEX('Raw Data'!$D$3:$D$502,MATCH(0,INDEX(COUNTIF(${get_column_letter(coach_name_col)}${SECTION_HEADER_ROW}:{get_column_letter(coach_name_col)}{r-1},'Raw Data'!$D$3:$D$502)+('Raw Data'!$D$3:$D$502=\"\"),0,0),0)),\"\")"
    )
    cc.font = Font(name="Arial", size=10, bold=True)
    cc.border = thin_border()
    cc.fill = PatternFill("solid", start_color=fill_clr)

    t_f = f"=IF({get_column_letter(coach_name_col)}{r}=\"\",\"\",IFERROR(SUMIF('Raw Data'!D3:D502,{get_column_letter(coach_name_col)}{r},'Raw Data'!K3:K502),0))"
    p_f = f"=IF({get_column_letter(coach_name_col)}{r}=\"\",\"\",IFERROR({get_column_letter(coach_total_col)}{r}/B4,0))"
    ur_f = (
        f"=IF({get_column_letter(coach_name_col)}{r}=\"\",\"\",IFERROR(SUMPRODUCT((\'Raw Data\'!$D$3:$D$502={get_column_letter(coach_name_col)}{r})*(\'Raw Data\'!$B$3:$B$502<>\"\")"
        f"/(COUNTIFS(\'Raw Data\'!$D$3:$D$502,\'Raw Data\'!$D$3:$D$502,\'Raw Data\'!$B$3:$B$502,\'Raw Data\'!$B$3:$B$502)+(\'Raw Data\'!$B$3:$B$502=\"\"))),0))"
    )
    for ci2, (fml, fmt) in enumerate(zip([t_f, p_f, ur_f], [money_fmt(), pct_fmt(), "0"]), coach_total_col):
        c = dash.cell(r, ci2, fml)
        c.number_format = fmt
        c.font = Font(name="Arial", size=10)
        c.border = thin_border()
        c.fill = PatternFill("solid", start_color=fill_clr)
        c.alignment = Alignment(horizontal="center")

coach_total_row = SECTION_DATA_START_ROW + COACH_DASH_ROWS
for ci, (lbl_or_fml, fmt) in enumerate(zip(
        ["TOTAL",
         f"=SUM({get_column_letter(coach_total_col)}{SECTION_DATA_START_ROW}:{get_column_letter(coach_total_col)}{coach_total_row-1})",
         f"=IFERROR({get_column_letter(coach_total_col)}{coach_total_row}/B4,0)",
         "=IFERROR(SUMPRODUCT(('Raw Data'!$B$3:$B$502<>\"\")/(COUNTIF('Raw Data'!$B$3:$B$502,'Raw Data'!$B$3:$B$502&\"\")+('Raw Data'!$B$3:$B$502=\"\"))),0)"],
        ["", money_fmt(), pct_fmt(), "0"]), coach_col_start):
    c = dash.cell(coach_total_row, ci, lbl_or_fml)
    c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=NAVY)
    c.border = thin_border()
    c.number_format = fmt
    c.alignment = Alignment(horizontal="center" if ci > coach_name_col else "left", vertical="center")

for i in range(EXP_CFG_ROWS):
    r = SECTION_DATA_START_ROW + i
    cfg_r = EXP_CFG_START_ROW + i
    fill_clr = GRAY if r % 2 == 0 else WHITE
    ec = dash.cell(r, etype_name_col, f"=IF(Config!C{cfg_r}=\"\",\"\",Config!C{cfg_r})")
    ec.font = Font(name="Arial", size=10, bold=True)
    ec.border = thin_border()
    ec.fill = PatternFill("solid", start_color=fill_clr)

    name_col_letter = get_column_letter(etype_name_col)
    total_col_letter = get_column_letter(etype_total_col)
    t_f = f"=IF({name_col_letter}{r}=\"\",\"\",IFERROR(SUMIF('Raw Data'!H3:H502,{name_col_letter}{r},'Raw Data'!K3:K502),0))"
    p_f = f"=IF({name_col_letter}{r}=\"\",\"\",IFERROR({total_col_letter}{r}/B4,0))"
    for ci2, (fml, fmt) in enumerate(zip([t_f, p_f], [money_fmt(), pct_fmt()]), etype_total_col):
        c = dash.cell(r, ci2, fml)
        c.number_format = fmt
        c.font = Font(name="Arial", size=10)
        c.border = thin_border()
        c.fill = PatternFill("solid", start_color=fill_clr)
        c.alignment = Alignment(horizontal="center")

etype_total_row = SECTION_DATA_START_ROW + EXP_CFG_ROWS
for ci, (v, fmt) in enumerate(zip(
        ["TOTAL",
         f"=SUM({get_column_letter(etype_total_col)}{SECTION_DATA_START_ROW}:{get_column_letter(etype_total_col)}{etype_total_row-1})",
         "100.0%"],
        ["", money_fmt(), pct_fmt()]), etype_col_start):
    c = dash.cell(etype_total_row, ci, v)
    c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", start_color=NAVY)
    c.border = thin_border()
    c.number_format = fmt
    c.alignment = Alignment(horizontal="center" if ci > etype_name_col else "left", vertical="center")

# Keep panel rows aligned visually.
max_panel_row = max(SECTION_DATA_START_ROW + REPORT_LIST_ROWS - 1, sport_total_row, coach_total_row, etype_total_row)
dash.row_dimensions[SECTION_TOP_ROW].height = SPEND_HEADER_ROW_HEIGHT
dash.row_dimensions[SECTION_HEADER_ROW].height = SPEND_HEADER_ROW_HEIGHT
for r in range(SECTION_DATA_START_ROW, max_panel_row + 1):
    dash.row_dimensions[r].height = SPEND_DATA_ROW_HEIGHT

# ── Instructions panel ─────────────────────────────────────────────────────
instr_col = 10
instr_start_row = INSTR_START_ROW
dash.merge_cells(f"J{instr_start_row}:Q{instr_start_row}")
hdr_style(dash[f"J{instr_start_row}"], bg=NAVY, sz=12)
dash[f"J{instr_start_row}"].value = "HOW TO USE THIS FILE"

instructions = [
    ("1. Paste Data",         "Go to 'Raw Data' tab. Paste your downloaded expense report starting at row 3."),
    ("2. Fill Key Fields",    "After pasting, use dropdown in column E (Recruiting Yes/No). Sports (C) and coaches (D) are pulled from your data automatically."),
    ("3. Review Notes",       "Use Column L for optional review notes when needed."),
    ("4. Refresh Dashboard",  "All dashboard tables update automatically via SUMIF formulas — no manual refresh needed."),
    ("5. Filter by Sport",    "Use Excel's AutoFilter on the Raw Data tab to review a single sport, or add a Slicer via Insert > Slicer if using a PivotTable."),
    ("6. Add Sports/Coaches", "Unhide the Config tab to add new sports, coaches, or expense types to the dropdown lists."),
]

for i, (title, detail) in enumerate(instructions, start=instr_start_row + 1):
    r = i
    tc = dash.cell(r, instr_col, f"  {title}")
    tc.font = Font(name="Arial", size=10, bold=True, color=NAVY)
    tc.fill = PatternFill("solid", start_color=LIGHT_BLUE)
    tc.border = thin_border()
    tc.alignment = Alignment(horizontal="left", vertical="center")
    dash.merge_cells(f"J{r}:K{r}")

    dc = dash.cell(r, 12, f"  {detail}")
    dc.font = Font(name="Arial", size=9, color=DARK_GRAY)
    dc.fill = PatternFill("solid", start_color=WHITE)
    dc.border = thin_border()
    dc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    dash.merge_cells(f"L{r}:Q{r}")
    dash.row_dimensions[r].height = 32

dash.freeze_panes = "A2"
dash.sheet_view.showGridLines = False

# ── Tab colors ─────────────────────────────────────────────────────────────
raw.sheet_properties.tabColor  = "2E75B6"
#dash.sheet_properties.tabColor = "ED7D31"
cfg.sheet_properties.tabColor  = "595959"

# move Dashboard to front
wb.move_sheet("Dashboard", offset=-2)

wb.save("athletic_expense_tracker.xlsx")
print("Done")
