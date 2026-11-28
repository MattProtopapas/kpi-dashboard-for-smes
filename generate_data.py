"""Generate two years of fake weekly KPI readings for a small distribution business.

Produces a long-format CSV (kpi_id, week_start, value) for the twelve KPIs in kpi_common.py. Each
series is a slow trend plus autocorrelated week-to-week noise. A short story is planted in the last
weeks so the dashboard has something to find:
  - supplier on-time delivery drifts down first (a leading indicator) ...
  - ... on-time-in-full delivery and the stockout rate follow a few weeks later (lagging / consequence)
  - a large customer starts paying late: overdue receivables jump, then days sales outstanding
  - gross margin keeps improving (a real, good change)
  - forecast accuracy has one freak week earlier in the history that recovers by itself (noise, not signal)
A small percentage of rows are deliberately corrupted (blanks, out-of-range values, unknown KPI ids, a
duplicate reading) so validate_data.py has real work to do - pass --error-rate 0 for a clean dataset.
"""

import argparse
import csv
import os
import random
from datetime import date, timedelta

from kpi_common import CSV_FIELDS, DEFAULT_END_WEEK, KPIS, RAW_DATA_PATH


def series_for(kpi: dict, weeks: int) -> list[float]:
    values = []
    noise = 0.0
    for t in range(weeks):
        noise = 0.2 * noise + random.gauss(0, kpi["noise"])
        level = kpi["base"] + kpi["trend"] * t / (weeks - 1)
        values.append(level + noise)

    n = weeks
    last = lambda k: range(n - k, n)  # noqa: E731  indexes of the last k weeks

    if kpi["id"] == "supplier_on_time_pct":
        for i, t in enumerate(last(10), start=1):
            values[t] -= 0.75 * i  # gradual slide, ending ~7.5 points down
    elif kpi["id"] == "otif_pct":
        for i, t in enumerate(last(6), start=1):
            values[t] -= 0.9 * i
    elif kpi["id"] == "stockout_rate_pct":
        for i, t in enumerate(last(5), start=1):
            values[t] += 0.35 * i
    elif kpi["id"] == "overdue_receivables_pct":
        for t in last(7):
            values[t] += 9.0
    elif kpi["id"] == "dso_days":
        for i, t in enumerate(last(5), start=1):
            values[t] += 1.9 * i
    elif kpi["id"] == "cash_runway_weeks":
        for i, t in enumerate(last(5), start=1):
            values[t] -= 0.5 * i
    elif kpi["id"] == "gross_margin_pct":
        for t in last(8):
            values[t] += 1.9
    elif kpi["id"] == "forecast_accuracy_pct":
        values[n - 60] -= 14.0  # one freak week, long ago, that recovered by itself
    return values


def generate_dataset(weeks: int, end_week: date, error_rate: float, seed: int | None) -> list[dict]:
    if seed is not None:
        random.seed(seed)

    rows: list[dict] = []
    for kpi in KPIS:
        for t, v in enumerate(series_for(kpi, weeks)):
            v = min(max(v, kpi["low"] + 0.01), kpi["high"] - 0.01)
            rows.append(
                {
                    "kpi_id": kpi["id"],
                    "week_start": (end_week - timedelta(weeks=weeks - 1 - t)).isoformat(),
                    "value": round(v, 2),
                }
            )

    n_errors = round(len(rows) * error_rate)
    for row in random.sample(rows, k=min(n_errors, len(rows))):
        corrupt_row(row)

    # Inject a duplicate (kpi, week) reading to exercise the validator's duplicate check.
    if error_rate > 0 and len(rows) > 1:
        dup = dict(rows[0])
        dup["value"] = round(float(dup["value"]) + 1, 2)
        rows.append(dup)

    return rows


def corrupt_row(row: dict) -> dict:
    """Introduce one realistic data-quality issue into a row, in place."""
    issue = random.choice(["blank_value", "out_of_range", "unknown_kpi", "bad_date"])
    if issue == "blank_value":
        row["value"] = ""
    elif issue == "out_of_range":
        row["value"] = -999
    elif issue == "unknown_kpi":
        row["kpi_id"] = "cash_runway_week"  # a typo
    elif issue == "bad_date":
        row["week_start"] = "2026-02-30"
    return row


def write_csv(rows: list[dict], path: str) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate fake weekly KPI data for the dashboard pipeline.")
    parser.add_argument("--weeks", type=int, default=104, help="Weeks of history (default: 104)")
    parser.add_argument("--end-week", type=str, default=DEFAULT_END_WEEK, help=f"Start date of the latest week (default: {DEFAULT_END_WEEK})")
    parser.add_argument(
        "--error-rate",
        type=float,
        default=0.01,
        help="Fraction of rows (0-1) to deliberately corrupt, to exercise validate_data.py (default: 0.01)",
    )
    parser.add_argument("--seed", type=int, default=None, help="Random seed for reproducible output")
    parser.add_argument("--output", type=str, default=RAW_DATA_PATH, help="Path to write the raw CSV to")
    args = parser.parse_args()

    if args.weeks < 70:
        parser.error("--weeks must be at least 70 (the control limits need a baseline)")

    rows = generate_dataset(args.weeks, date.fromisoformat(args.end_week), args.error_rate, args.seed)
    write_csv(rows, args.output)
    print(f"Generated {len(rows)} rows ({round(args.error_rate * 100)}% target error rate) -> {args.output}")


if __name__ == "__main__":
    main()
