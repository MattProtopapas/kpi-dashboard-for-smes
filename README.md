# One-Page KPI Dashboard for SMEs

A small pipeline that generates two years of fake weekly KPI readings for a small distribution
business, validates them, and turns twelve KPIs into a one-page Excel dashboard that says which
moves are **real** and which are just noise — with control limits, data-driven targets, a KPI tree
and a "what to do when it moves" note for each tile.

The question it answers: **which numbers should an owner look at every week, and when does a
move deserve action?** There is one KPI (or two) for each area of the 2026 Matt Pro Analytics blog:
cash, receivables, margin, sales, planning, stock, delivery, quality, suppliers and customers.

- **Leading vs. lagging** — leading indicators (supplier on-time delivery, forecast accuracy, stockout rate,
  overdue receivables, cash runway) warn first; lagging ones (OTIF, DSO, churn, margin) confirm afterwards.
- **KPI tree** — the *KPI Tree* sheet shows which KPIs feed which, e.g. supplier on-time → stockouts → OTIF → churn → sales → cash.
- **Targets from the data** — the target is the top quartile of the baseline (75th percentile for "higher is better",
  25th for "lower is better"): a stretch you have already shown you can reach, not a round number.
- **Control-chart thinking** — per KPI the centre line is the baseline mean and sigma is the standard deviation of the
  baseline around its own trend line; limits are ±3 sigma. As of the latest week a KPI **signals** if (1) the latest point is
  beyond 3 sigma, (2) two of the last three points are beyond 2 sigma on the same side, or (3) every point in the recent
  window is on the same side of the centre line.
- **Status** — **Red** = signal in the bad direction (act this week); **Amber** = no signal but the 4-week average misses
  the target (watch); **Green** = on target, or a real improvement.

The generated data has a short story planted in it: supplier on-time delivery slides first, then OTIF and the stockout
rate follow; a large customer starts paying late, so overdue receivables jump and DSO and cash runway follow; gross margin
keeps improving; and forecast accuracy has one freak week long ago that recovered by itself (noise, not a signal).

> Seasonal KPIs should be compared with the same weeks last year rather than a flat baseline; this demo's series are
> not seasonal, to keep the idea simple.

## How it works

Three scripts, run in order, each consuming the previous one's output:

1. **`generate_data.py`** — creates 104 weeks of readings for the twelve KPIs (slow trend + week-to-week noise + the
   planted story) in long format (`kpi_id, week_start, value`) and writes `data/kpi_weekly_raw.csv`. A small
   percentage of rows are deliberately corrupted (blank values, out-of-range values, a mistyped KPI id, an impossible
   date, a duplicate reading) so the next step has real errors to catch.
2. **`validate_data.py`** — checks every row against the schema in `kpi_common.py` (via
   [pydantic](https://docs.pydantic.dev/)), including that the KPI exists and the value is in its plausible range, drops
   invalid or duplicate rows, and writes:
   - `data/kpi_weekly_validated.csv` — the clean rows
   - `data/validation_report.txt` — what was rejected and why
3. **`analyze_kpis.py`** — reads `data/kpi_weekly_validated.csv` and writes `output/kpi_dashboard.xlsx` with six sheets:
   - **Dashboard** — the one page: a coloured tile per KPI (latest value, 4-week average, target, status) and the actions for the red ones
   - **KPI Detail** — control limits, target, signal, drivers, what to do when it moves, and the blog post it comes from
   - **KPI Tree** — which KPIs feed which
   - **Charts** — a control chart per KPI (weekly value, centre line, limits)
   - **Control Data** — the numbers behind the charts
   - **Input Data** — the validated records the analysis ran on

`kpi_common.py` holds the KPI catalogue (definitions, drivers and actions), the shared data model and file paths.

> **Example results:** the generated data and workbook (seed 42) are committed in [`data/`](./data) and [`output/`](./output).

## Setup

### 1. Get the code

```powershell
git clone <your-repo-url>
cd kpi-dashboard-for-smes
```

### 2. Create and activate a virtual environment

**Windows (PowerShell):**

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Install dependencies

```powershell
pip install -r requirements.txt
```

Requires Python 3.10+ (uses `statistics.linear_regression` and PEP 604 type hints; no `scipy` or `numpy` needed).

## Usage

Run the three scripts in order from the project root, with the virtual environment activated:

```powershell
python generate_data.py --weeks 104 --error-rate 0.01 --seed 42
python validate_data.py
python analyze_kpis.py
```

Then open `output/kpi_dashboard.xlsx`.

### Options

| Script | Flag | Default | Description |
| --- | --- | --- | --- |
| `generate_data.py` | `--weeks` | `104` | Weeks of history (at least 70) |
| | `--end-week` | `2026-11-23` | Start date of the latest week |
| | `--error-rate` | `0.01` | Fraction of rows to deliberately corrupt (`0` for a clean dataset) |
| | `--seed` | none | Random seed, for reproducible output |
| | `--output` | `data/kpi_weekly_raw.csv` | Where to write the raw data |
| `validate_data.py` | `--input` | `data/kpi_weekly_raw.csv` | File to validate |
| | `--output` | `data/kpi_weekly_validated.csv` | Where to write the cleaned data |
| | `--report` | `data/validation_report.txt` | Where to write the rejection report |
| `analyze_kpis.py` | `--input` | `data/kpi_weekly_validated.csv` | File to analyze |
| | `--output` | `output/kpi_dashboard.xlsx` | Where to write the results workbook |
| | `--recent-weeks` | `8` | Recent weeks checked for signals |
| | `--baseline-weeks` | `52` | Weeks before the recent window used for limits and targets |

To use your own KPIs, edit the catalogue in `kpi_common.py` (name, direction, valid range, drivers, action) and feed
the CSV in the same long format. Readings dropped by validation leave gaps; the analysis simply uses the weeks that remain.

## Project layout

```
kpi-dashboard-for-smes/
├── kpi_common.py           # KPI catalogue, shared schema + file paths
├── generate_data.py        # step 1: fake data generation + planted story
├── validate_data.py        # step 2: schema validation / cleaning
├── analyze_kpis.py         # step 3: limits, targets, signals, dashboard -> Excel
├── requirements.txt
├── data/                   # synthetic CSVs + validation report (committed)
└── output/                 # Excel workbook (committed)
```

Unlike some sibling demos, `data/` and `output/` are **committed** so you can open the synthetic inputs
and the results without running anything. Only `.venv/`, caches and editor files are gitignored.

> **Disclaimer** — This software is provided for educational and demonstration purposes only. See the full [Disclaimer & EULA](./DISCLAIMER.md) for details.
