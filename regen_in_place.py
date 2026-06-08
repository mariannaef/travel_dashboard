import ast
import colorsys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill

def build_shaded_palette(count):
    colors = []
    for i in range(count):
        hue = (i * 0.61803398875) % 1.0
        light = 0.88 - (0.06 if i % 2 else 0.0)
        sat = 0.33 + (0.08 if i % 3 == 0 else 0.0)
        r, g, b = colorsys.hls_to_rgb(hue, light, sat)
        colors.append(f"{int(r*255):02X}{int(g*255):02X}{int(b*255):02X}")
    return colors


DEFAULT_SPORTS = [
    "Men's Basketball",
    "Women's Basketball",
    "Football",
    "Soccer",
    "Baseball",
    "Softball",
    "Men's Track & Field",
    "Women's Track & Field",
    "Men's Tennis",
    "Women's Tennis",
    "Volleyball",
    "Men's Golf",
    "Women's Golf",
]


def load_sports_from_dashboard_clean(path: Path):
    try:
        source = path.read_text(encoding="utf-8")
        tree = ast.parse(source)
    except OSError:
        return DEFAULT_SPORTS

    for node in tree.body:
        if isinstance(node, ast.Assign):
            for target in node.targets:
                if isinstance(target, ast.Name) and target.id == "sports":
                    try:
                        value = ast.literal_eval(node.value)
                        if isinstance(value, list) and all(isinstance(v, str) for v in value):
                            return value
                    except (ValueError, SyntaxError):
                        return DEFAULT_SPORTS
    return DEFAULT_SPORTS


DASHBOARD_CLEAN_PATH = Path(__file__).with_name("dashboard_clean.py")
SPORTS = load_sports_from_dashboard_clean(DASHBOARD_CLEAN_PATH)

SPORT_COLOR_PALETTE = build_shaded_palette(max(len(SPORTS), 15))
SPORT_COLOR_MAP = {
    sport_name: SPORT_COLOR_PALETTE[idx]
    for idx, sport_name in enumerate(SPORTS)
}

TARGETS = [
    Path("athletic_expense_tracker.xlsx"),
    Path("travel_expense.xlsx"),
]


def clear_conditional_formatting(ws):
    # openpyxl does not expose a public clear API for CF rules.
    if hasattr(ws.conditional_formatting, "_cf_rules"):
        ws.conditional_formatting._cf_rules.clear()


def apply_raw_sheet_updates(wb):
    if "Raw Data" not in wb.sheetnames:
        return

    raw = wb["Raw Data"]
    max_row = max(raw.max_row, 502)

    # Remove old CF and re-apply deterministic hard-coded sport-name rules.
    clear_conditional_formatting(raw)
    for sport_name, sport_color in SPORT_COLOR_MAP.items():
        sport_text = sport_name.replace('"', '""')
        row_fill = PatternFill(fill_type="solid", start_color=sport_color, end_color=sport_color)
        raw.conditional_formatting.add(
            f"A3:L{max_row}",
            FormulaRule(
                formula=[f'AND($C3<>"",$C3="{sport_text}")'],
                fill=row_fill,
                stopIfTrue=True,
            ),
        )

    # Disable row stripes so CF row colors remain visible.
    tables = list(getattr(raw, "_tables", []))
    for tbl in tables:
        tsi = getattr(tbl, "tableStyleInfo", None)
        if tsi is not None:
            tsi.showRowStripes = False


def apply_dashboard_chart_colors(wb):
    if "Dashboard" not in wb.sheetnames:
        return

    dash = wb["Dashboard"]
    sport_colors = list(SPORT_COLOR_MAP.values())
    charts = getattr(dash, "_charts", [])
    for chart in charts:
        # Keep the coach chart legend/colors aligned with sport row colors.
        if getattr(chart, "title", None) and "Coach Spending" in str(chart.title):
            for i, ser in enumerate(chart.series):
                color = sport_colors[i % len(sport_colors)]
                ser.graphicalProperties.solidFill = color
                ser.graphicalProperties.line.solidFill = color


def update_file(path: Path):
    if not path.exists():
        print(f"SKIP {path}: not found")
        return

    try:
        wb = load_workbook(path)
        apply_raw_sheet_updates(wb)
        apply_dashboard_chart_colors(wb)
        wb.save(path)
        print(f"UPDATED {path}")
    except PermissionError:
        print(f"LOCKED {path}: close the workbook in Excel and rerun")


if __name__ == "__main__":
    for target in TARGETS:
        update_file(target)
