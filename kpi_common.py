"""Shared constants, KPI catalogue and data model for the one-page KPI dashboard tool.

Used by generate_data.py, validate_data.py, and analyze_kpis.py so all three scripts agree on
which KPIs exist, what a valid weekly reading looks like, and what to do when each one moves.

The twelve KPIs are one or two per area covered by the Matt Pro Analytics blog's 2026 posts.
"""

from datetime import date

from pydantic import BaseModel, ConfigDict, Field, model_validator

DEFAULT_END_WEEK = "2026-11-23"  # Monday of the latest week in the demo data

RAW_DATA_PATH = "data/kpi_weekly_raw.csv"
VALIDATED_DATA_PATH = "data/kpi_weekly_validated.csv"
VALIDATION_REPORT_PATH = "data/validation_report.txt"
OUTPUT_WORKBOOK_PATH = "output/kpi_dashboard.xlsx"

CSV_FIELDS = ["kpi_id", "week_start", "value"]

# base/trend/noise are used only by generate_data.py; the rest is the dashboard's definition of each KPI.
# trend = total change in the underlying level over the two years of history; noise = week-to-week std dev.
KPIS = [
    {
        "id": "cash_runway_weeks", "name": "Cash runway", "area": "Cash", "kind": "Leading", "better": "higher", "unit": "weeks",
        "low": 0, "high": 60, "base": 10.0, "trend": 0.5, "noise": 0.6,
        "drivers": "Falls when receivables slow, stock grows or margin shrinks",
        "post": "How much cash does a small business need",
        "action": "Below the red line: delay discretionary spend, chase overdue invoices today, and talk to the bank before you need to.",
    },
    {
        "id": "dso_days", "name": "Days sales outstanding", "area": "Receivables", "kind": "Lagging", "better": "lower", "unit": "days",
        "low": 0, "high": 200, "base": 54.0, "trend": -1.5, "noise": 1.8,
        "drivers": "Customer payment habits, invoicing speed, a few large slow payers",
        "post": "Why is the cash from your sales arriving so late",
        "action": "Open the ageing table, call the top overdue accounts, and check whether one big customer explains the move.",
    },
    {
        "id": "overdue_receivables_pct", "name": "Overdue receivables", "area": "Receivables", "kind": "Leading", "better": "lower", "unit": "%",
        "low": 0, "high": 100, "base": 21.0, "trend": -1.0, "noise": 2.2,
        "drivers": "Early warning for DSO: lateness shows here weeks before it moves DSO",
        "post": "Why is the cash from your sales arriving so late",
        "action": "Send reminders on 1-30 day items now, before they reach the 60-day bucket and move DSO.",
    },
    {
        "id": "gross_margin_pct", "name": "Gross margin", "area": "Margin", "kind": "Lagging", "better": "higher", "unit": "%",
        "low": 0, "high": 100, "base": 37.0, "trend": 1.5, "noise": 0.7,
        "drivers": "Price, product mix, supplier costs, returns",
        "post": "Which of your products actually make money",
        "action": "Check mix first (is a low-margin product growing?), then supplier price changes, then discounting.",
    },
    {
        "id": "weekly_sales", "name": "Weekly sales", "area": "Sales", "kind": "Lagging", "better": "higher", "unit": "EUR k",
        "low": 0, "high": 1000, "base": 52.0, "trend": 4.0, "noise": 2.6,
        "drivers": "Demand, price, availability, promotions",
        "post": "How can a small business forecast demand",
        "action": "Compare with the forecast: a gap in demand is a marketing question; a gap in availability is a stock question.",
    },
    {
        "id": "forecast_accuracy_pct", "name": "Forecast accuracy", "area": "Planning", "kind": "Leading", "better": "higher", "unit": "%",
        "low": 0, "high": 100, "base": 81.0, "trend": 3.0, "noise": 2.4,
        "drivers": "Drives safety stock, stockouts and purchasing",
        "post": "How can a small business forecast demand",
        "action": "Review the SKUs with the biggest errors; re-fit seasonality or add known promotions before the next order cycle.",
    },
    {
        "id": "inventory_days", "name": "Inventory days", "area": "Stock", "kind": "Lagging", "better": "lower", "unit": "days",
        "low": 0, "high": 300, "base": 61.0, "trend": -3.0, "noise": 1.9,
        "drivers": "Purchasing, forecast accuracy, supplier lead times",
        "post": "How much working capital should be tied up in inventory",
        "action": "List the slow movers by value, stop re-ordering them and decide on a clearance price.",
    },
    {
        "id": "stockout_rate_pct", "name": "Stockout rate", "area": "Stock", "kind": "Leading", "better": "lower", "unit": "%",
        "low": 0, "high": 100, "base": 3.6, "trend": -0.4, "noise": 0.5,
        "drivers": "Safety stock, forecast accuracy, supplier reliability",
        "post": "Inventory control for small and medium companies",
        "action": "Re-run reorder points for the affected SKUs; ask whether the cause is demand or a late supplier.",
    },
    {
        "id": "otif_pct", "name": "On time, in full", "area": "Delivery", "kind": "Lagging", "better": "higher", "unit": "%",
        "low": 0, "high": 100, "base": 90.0, "trend": 2.0, "noise": 1.2,
        "drivers": "Stock availability, supplier on-time delivery, picking and carrier performance",
        "post": "Are your orders arriving on time and in full",
        "action": "Pareto the late orders by cause (stock, picking, carrier) and fix the largest cause first.",
    },
    {
        "id": "first_pass_yield_pct", "name": "First-pass yield", "area": "Quality", "kind": "Lagging", "better": "higher", "unit": "%",
        "low": 0, "high": 100, "base": 96.0, "trend": 0.8, "noise": 0.5,
        "drivers": "Process stability, material quality, operator training",
        "post": "How can a small manufacturer keep quality under control",
        "action": "Check the control chart for the failing process step and look for a change in material, machine or shift.",
    },
    {
        "id": "supplier_on_time_pct", "name": "Supplier on-time delivery", "area": "Suppliers", "kind": "Leading", "better": "higher", "unit": "%",
        "low": 0, "high": 100, "base": 89.0, "trend": 1.0, "noise": 1.3,
        "drivers": "Feeds stockouts and on-time-in-full delivery two to four weeks later",
        "post": "Which suppliers can a small business trust",
        "action": "Call the suppliers with the worst recent weeks, raise safety stock on their items, and line up a backup.",
    },
    {
        "id": "customer_churn_pct", "name": "Customer churn (4-week)", "area": "Customers", "kind": "Lagging", "better": "lower", "unit": "%",
        "low": 0, "high": 100, "base": 3.4, "trend": -0.3, "noise": 0.35,
        "drivers": "Delivery performance, price changes, service quality",
        "post": "Which customers are about to leave",
        "action": "Pull the at-risk list, call the top accounts this week and check whether late deliveries preceded the loss.",
    },
]

KPI_BY_ID = {k["id"]: k for k in KPIS}


class KpiReading(BaseModel):
    """One weekly value of one KPI."""

    model_config = ConfigDict(extra="ignore")

    kpi_id: str = Field(min_length=1)
    week_start: date
    value: float

    @model_validator(mode="after")
    def known_and_in_range(self):
        kpi = KPI_BY_ID.get(self.kpi_id)
        if kpi is None:
            raise ValueError(f"unknown kpi_id '{self.kpi_id}'")
        if not kpi["low"] <= self.value <= kpi["high"]:
            raise ValueError(f"value {self.value} outside the plausible range {kpi['low']}-{kpi['high']} for {self.kpi_id}")
        return self
