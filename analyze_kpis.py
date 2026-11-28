"""Turn twelve weekly KPI series into a one-page dashboard that says which moves are real.

Reads the validated long-format CSV produced by validate_data.py and writes a brand-new Excel workbook with:
  - Dashboard      one page: a tile per KPI (latest value, target, status), plus "needs attention" actions
  - KPI Detail     every KPI with its control limits, target, signal, drivers and what to do when it moves
  - KPI Tree       which KPIs feed which (leading indicators -> lagging results -> cash)
  - Charts         a control chart per KPI (weekly value, centre line, control limits)
  - Control Data   the numbers behind the charts
  - Input Data     the validated records the analysis was run on

Method (per KPI, all thresholds overridable from the command line):
  - Baseline        the --baseline-weeks (default 52) weeks before the most recent --recent-weeks (default 8).
  - Centre line     baseline mean.  Sigma = standard deviation of the baseline around its own trend line, so a slow
                    drift in the baseline does not inflate the limits (and does not count as "noise" either).
  - Control limits  centre line +/- 3 sigma.
  - Target          the top quartile of the baseline (75th percentile for "higher is better", 25th percentile for
                    "lower is better"): a stretch you have already demonstrated you can reach.
  - Signal          a real change, not noise, if as of the latest week any of these holds:
                      1. the latest point is beyond 3 sigma
                      2. two of the last three points are beyond 2 sigma on the same side
                      3. every point in the recent window is on the same side of the centre line
                    (a single odd week earlier in the window that has since recovered is not a signal)
  - Status          Red   = signal in the bad direction (act this week)
                    Amber = no signal, but the 4-week average misses the target (watch)
                    Green = on target, or a signal in the good direction (real improvement)
"""

import argparse
import csv
import os
import statistics
from collections import defaultdict
from datetime import date

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from kpi_common import CSV_FIELDS, KPI_BY_ID, KPIS, OUTPUT_WORKBOOK_PATH, VALIDATED_DATA_PATH, KpiReading

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
AMBER_FILL = PatternFill("solid", fgColor="FFEB9C")
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
GREY_FILL = PatternFill("solid", fgColor="F2F2F2")

DETAIL_FIELDS = [
    "kpi_id",
    "name",
    "area",
    "kind",
    "better",
    "unit",
    "latest",
    "avg_last_4_weeks",
    "baseline_mean",
    "sigma",
    "lower_limit",
    "upper_limit",
    "target",
    "gap_to_target",
    "status",
    "signal",
    "drivers",
    "what_to_do_when_it_moves",
    "source_post",
]

# Which KPIs move which others. Leading indicators warn first; lagging ones confirm.
FEEDS = {
    "supplier_on_time_pct": ["stockout_rate_pct", "otif_pct"],
    "forecast_accuracy_pct": ["stockout_rate_pct", "inventory_days"],
    "stockout_rate_pct": ["otif_pct", "weekly_sales"],
    "first_pass_yield_pct": ["gross_margin_pct", "otif_pct"],
    "otif_pct": ["customer_churn_pct"],
    "customer_churn_pct": ["weekly_sales"],
    "weekly_sales": ["cash_runway_weeks"],
    "overdue_receivables_pct": ["dso_days"],
    "dso_days": ["cash_runway_weeks"],
    "inventory_days": ["cash_runway_weeks"],
    "gross_margin_pct": ["cash_runway_weeks"],
    "cash_runway_weeks": [],
}


class Settings:
    def __init__(self, args: argparse.Namespace):
        self.recent = args.recent_weeks
        self.baseline = args.baseline_weeks


def read_readings(path: str) -> dict[str, list[tuple[date, float]]]:
    series: dict[str, list[tuple[date, float]]] = defaultdict(list)
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            r = KpiReading(**row)
            series[r.kpi_id].append((r.week_start, r.value))
    for pts in series.values():
        pts.sort()
    return series


def fmt(value: float, unit: str) -> str:
    if unit == "%":
        return f"{value:.1f}%"
    if unit == "EUR k":
        return f"EUR {value:,.1f}k"
    return f"{value:.1f} {unit}"


def detect_signals(recent: list[float], mean: float, sigma: float) -> list[tuple[str, str]]:
    """Return [(rule description, 'above'|'below')] for the recent points."""
    if sigma <= 0:
        return []
    z = [(x - mean) / sigma for x in recent]
    found: list[tuple[str, str]] = []

    # Rules are judged at the latest week: is the KPI in a signalling state *now*?
    if abs(z[-1]) > 3:
        found.append(("latest point beyond 3 sigma", "above" if z[-1] > 0 else "below"))
    w = z[-3:]
    if sum(1 for v in w if v > 2) >= 2:
        found.append(("2 of the last 3 points beyond 2 sigma", "above"))
    elif sum(1 for v in w if v < -2) >= 2:
        found.append(("2 of the last 3 points beyond 2 sigma", "below"))
    if len(z) >= 6 and all(v > 0 for v in z):
        found.append((f"last {len(z)} weeks all above the centre line", "above"))
    elif len(z) >= 6 and all(v < 0 for v in z):
        found.append((f"last {len(z)} weeks all below the centre line", "below"))
    return found


def analyse_kpi(kpi: dict, pts: list[tuple[date, float]], s: Settings) -> dict:
    values = [v for _, v in pts]
    recent = values[-s.recent :]
    base = values[-(s.recent + s.baseline) : -s.recent]
    mean = statistics.mean(base)
    slope, intercept = statistics.linear_regression(range(len(base)), base)
    residuals = [x - (intercept + slope * i) for i, x in enumerate(base)]
    sigma = statistics.stdev(residuals)
    q1, _, q3 = statistics.quantiles(base, n=4, method="inclusive")
    higher = kpi["better"] == "higher"
    target = q3 if higher else q1
    latest = values[-1]
    avg4 = statistics.mean(values[-4:])

    signals = detect_signals(recent, mean, sigma)
    bad_side = "below" if higher else "above"
    sides = {side for _, side in signals}
    gap = avg4 - target  # positive = above target
    meets_target = gap >= 0 if higher else gap <= 0

    if bad_side in sides and not (len(sides) == 2 and signals[-1][1] != bad_side):
        status = "Red"
    elif sides:
        status = "Green (improving)"
    elif meets_target:
        status = "Green"
    else:
        status = "Amber"
    status_text = {
        "Red": "RED: getting worse, a real signal",
        "Amber": "AMBER: off target, within normal variation",
        "Green": "GREEN: on target",
        "Green (improving)": "GREEN: real improvement",
    }[status]

    return {
        "kpi_id": kpi["id"],
        "name": kpi["name"],
        "area": kpi["area"],
        "kind": kpi["kind"],
        "better": f"{kpi['better']} is better",
        "unit": kpi["unit"],
        "latest": round(latest, 2),
        "avg_last_4_weeks": round(avg4, 2),
        "baseline_mean": round(mean, 2),
        "sigma": round(sigma, 2),
        "lower_limit": round(mean - 3 * sigma, 2),
        "upper_limit": round(mean + 3 * sigma, 2),
        "target": round(target, 2),
        "gap_to_target": round(gap, 2),
        "status": status_text,
        "status_key": status,
        "signal": "; ".join(f"{r} ({side})" for r, side in signals) or "none: moves are within normal variation",
        "drivers": kpi["drivers"],
        "what_to_do_when_it_moves": kpi["action"],
        "source_post": kpi["post"],
    }


def autosize_columns(ws, cap: int = 70) -> None:
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells[:300] if c.value is not None), default=10)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(length + 2, cap)


def write_sheet(ws, fieldnames: list[str], rows: list[dict]) -> None:
    ws.append(fieldnames)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append([row.get(f, "") for f in fieldnames])
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(fieldnames))}{len(rows) + 1}"
    autosize_columns(ws)


FILL_FOR = {"Red": RED_FILL, "Amber": AMBER_FILL, "Green": GREEN_FILL, "Green (improving)": GREEN_FILL}
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def build_dashboard(ws, results: list[dict], as_of: date) -> None:
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for c in range(2, 10):
        ws.column_dimensions[get_column_letter(c)].width = 17

    ws["B1"] = "Weekly KPI dashboard"
    ws["B1"].font = Font(size=18, bold=True, color="1F4E78")
    counts = {k: sum(1 for r in results if r["status_key"] == k) for k in FILL_FOR}
    ws["B2"] = (
        f"Week starting {as_of.isoformat()}  |  {counts['Red']} red, {counts['Amber']} amber, "
        f"{counts['Green'] + counts['Green (improving)']} green  |  Leading indicators warn first, lagging ones confirm"
    )
    ws["B2"].font = Font(italic=True, color="595959")

    top = 4
    tile_h = 6  # 5 rows + 1 spacer
    for i, r in enumerate(results):
        row0 = top + (i // 4) * tile_h
        col0 = 2 + (i % 4) * 2
        c1, c2 = get_column_letter(col0), get_column_letter(col0 + 1)
        fill = FILL_FOR[r["status_key"]]
        unit = r["unit"]
        lines = [
            (r["name"], Font(bold=True, size=11), 18),
            (fmt(r["latest"], unit), Font(bold=True, size=20), 32),
            (f"4-wk avg {fmt(r['avg_last_4_weeks'], unit)}", Font(size=9), 15),
            (f"Target {fmt(r['target'], unit)}", Font(size=9), 15),
            (f"{r['status']}  |  {r['kind']}", Font(size=8, bold=True), 26),
        ]
        for k, (text, font, height) in enumerate(lines):
            rr = row0 + k
            ws.merge_cells(f"{c1}{rr}:{c2}{rr}")
            cell = ws[f"{c1}{rr}"]
            cell.value = text
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for col in (c1, c2):
                ws[f"{col}{rr}"].fill = fill
                ws[f"{col}{rr}"].border = BOX
            ws.row_dimensions[rr].height = height

    attention_row = top + 3 * tile_h + 1
    ws[f"B{attention_row}"] = "Needs attention this week"
    ws[f"B{attention_row}"].font = Font(size=13, bold=True, color="1F4E78")
    reds = [r for r in results if r["status_key"] == "Red"]
    nxt = attention_row + 1
    if not reds:
        ws[f"B{nxt}"] = "Nothing red: every move this week is within normal variation or an improvement."
        nxt += 1
    for r in reds:
        ws.merge_cells(f"B{nxt}:I{nxt}")
        ws[f"B{nxt}"] = f"{r['name']} ({r['kind'].lower()}): {r['what_to_do_when_it_moves']}"
        ws[f"B{nxt}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws[f"B{nxt}"].fill = RED_FILL
        ws.row_dimensions[nxt].height = 32
        nxt += 1

    nxt += 1
    ambers = [r for r in results if r["status_key"] == "Amber"]
    if ambers:
        ws[f"B{nxt}"] = "Watch list (off target, no real signal yet): " + ", ".join(r["name"] for r in ambers)
        ws[f"B{nxt}"].font = Font(italic=True)
        nxt += 1
    improving = [r for r in results if r["status_key"] == "Green (improving)"]
    if improving:
        ws[f"B{nxt}"] = "Real improvements: " + ", ".join(r["name"] for r in improving)
        ws[f"B{nxt}"].font = Font(italic=True)


def build_tree_rows(results: list[dict]) -> list[dict]:
    by_id = {r["kpi_id"]: r for r in results}
    rows = []
    order = sorted(KPIS, key=lambda k: (k["kind"] != "Leading", k["area"]))
    for kpi in order:
        r = by_id[kpi["id"]]
        feeds = FEEDS.get(kpi["id"], [])
        rows.append(
            {
                "kpi": kpi["name"],
                "kind": kpi["kind"],
                "area": kpi["area"],
                "feeds_into": ", ".join(KPI_BY_ID[f]["name"] for f in feeds) or "(top of the tree: the number the owner worries about)",
                "status": r["status"],
                "status_key": r["status_key"],
            }
        )
    return rows


def build_control_sheets(wb: Workbook, series, results: list[dict], s: Settings) -> None:
    ws_data = wb.create_sheet("Control Data")
    ws_charts = wb.create_sheet("Charts")
    by_id = {r["kpi_id"]: r for r in results}

    for k, kpi in enumerate(KPIS):
        pts = series[kpi["id"]]
        r = by_id[kpi["id"]]
        c0 = k * 6 + 1
        headers = ["week_start", kpi["name"], "centre line", "upper limit", "lower limit"]
        for j, h in enumerate(headers):
            cell = ws_data.cell(row=1, column=c0 + j, value=h)
            cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        for i, (d, v) in enumerate(pts, start=2):
            ws_data.cell(row=i, column=c0, value=d.isoformat())
            ws_data.cell(row=i, column=c0 + 1, value=v)
            ws_data.cell(row=i, column=c0 + 2, value=r["baseline_mean"])
            ws_data.cell(row=i, column=c0 + 3, value=r["upper_limit"])
            ws_data.cell(row=i, column=c0 + 4, value=r["lower_limit"])
        for j in range(5):
            ws_data.column_dimensions[get_column_letter(c0 + j)].width = 13

        chart = LineChart()
        chart.title = f"{kpi['name']} ({kpi['unit']}) - {r['status'].split(':')[0]}"
        chart.height, chart.width = 7.5, 15
        chart.add_data(Reference(ws_data, min_col=c0 + 1, max_col=c0 + 4, min_row=1, max_row=len(pts) + 1), titles_from_data=True)
        chart.set_categories(Reference(ws_data, min_col=c0, min_row=2, max_row=len(pts) + 1))
        chart.x_axis.tickLblSkip = 13
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.legend.position = "b"
        palette = ["1F4E78", "7F7F7F", "C00000", "C00000"]
        for ser, colour in zip(chart.series, palette):
            ser.graphicalProperties.line.solidFill = colour
            ser.smooth = False
        chart.series[0].graphicalProperties.line.width = 22000
        for ser in chart.series[1:]:
            ser.graphicalProperties.line.width = 9000
            ser.graphicalProperties.line.dashStyle = "dash"
        anchor = f"{get_column_letter(1 + (k % 3) * 9)}{1 + (k // 3) * 16}"
        ws_charts.add_chart(chart, anchor)


def build_workbook(input_rows, results, series, as_of: date, s: Settings) -> Workbook:
    wb = Workbook()

    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    build_dashboard(ws_dash, results, as_of)

    order = {"Red": 0, "Amber": 1, "Green (improving)": 2, "Green": 3}
    ws_detail = wb.create_sheet("KPI Detail")
    write_sheet(ws_detail, DETAIL_FIELDS, sorted(results, key=lambda r: (order[r["status_key"]], r["area"])))
    for row in ws_detail.iter_rows(min_row=2):
        key = next(r["status_key"] for r in results if r["kpi_id"] == row[0].value)
        row[DETAIL_FIELDS.index("status")].fill = FILL_FOR[key]
    ws_detail.column_dimensions[get_column_letter(DETAIL_FIELDS.index("what_to_do_when_it_moves") + 1)].width = 90
    ws_detail.column_dimensions[get_column_letter(DETAIL_FIELDS.index("drivers") + 1)].width = 70
    ws_detail.column_dimensions[get_column_letter(DETAIL_FIELDS.index("signal") + 1)].width = 60

    tree_rows = build_tree_rows(results)
    ws_tree = wb.create_sheet("KPI Tree")
    fields = ["kpi", "kind", "area", "feeds_into", "status"]
    write_sheet(ws_tree, fields, tree_rows)
    for row in ws_tree.iter_rows(min_row=2):
        row[4].fill = FILL_FOR[tree_rows[row[0].row - 2]["status_key"]]

    build_control_sheets(wb, series, results, s)

    ws_input = wb.create_sheet("Input Data")
    write_sheet(ws_input, CSV_FIELDS, input_rows)
    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Build a one-page KPI dashboard with control limits, targets and signals; write results to Excel.")
    parser.add_argument("--input", type=str, default=VALIDATED_DATA_PATH, help="Path to the validated CSV")
    parser.add_argument("--output", type=str, default=OUTPUT_WORKBOOK_PATH, help="Path to write the Excel workbook to")
    parser.add_argument("--recent-weeks", type=int, default=8, help="Recent weeks checked for signals (default: 8)")
    parser.add_argument("--baseline-weeks", type=int, default=52, help="Weeks before the recent window used for limits and targets (default: 52)")
    args = parser.parse_args()

    s = Settings(args)
    series = read_readings(args.input)
    with open(args.input, newline="", encoding="utf-8") as f:
        input_rows = list(csv.DictReader(f))

    missing = [k["id"] for k in KPIS if len(series.get(k["id"], [])) < s.recent + 20]
    if missing:
        raise SystemExit(f"Not enough history for: {', '.join(missing)}")

    results = [analyse_kpi(k, series[k["id"]], s) for k in KPIS]
    as_of = max(pts[-1][0] for pts in series.values())

    wb = build_workbook(input_rows, results, series, as_of, s)
    os.makedirs(os.path.dirname(args.output) or ".", exist_ok=True)
    wb.save(args.output)

    counts = {k: sum(1 for r in results if r["status_key"] == k) for k in FILL_FOR}
    print(f"Built dashboard for {len(results)} KPIs (week of {as_of}) -> {args.output}")
    print(f"{counts['Red']} red, {counts['Amber']} amber, {counts['Green'] + counts['Green (improving)']} green.")
    for r in results:
        if r["status_key"] == "Red":
            print(f"  RED  {r['name']}: {r['signal']}")


if __name__ == "__main__":
    main()
