"""
README
======
Purpose
-------
Generate a CEO-ready executive dashboard from the `Team_Input` worksheet in
`product_roadmap_biweekly_template.xlsx` (or any workbook that follows the same
schema).

What this script does
---------------------
1. Loads and normalizes the Team_Input data.
2. Validates mandatory columns and row-level mandatory fields.
3. Cleans and standardizes key categorical/date/numeric fields.
4. Builds KPI and analysis tables required for leadership reporting.
5. Exports a formatted Excel dashboard file with multiple tabs and charts.

Requirements
------------
- Python 3.9+
- pandas
- xlsxwriter

Install dependencies
--------------------
    pip install pandas xlsxwriter openpyxl

Run
---
    python dashboard_generator.py \
      --input product_roadmap_biweekly_template.xlsx \
      --output CEO_Executive_Dashboard.xlsx

Notes
-----
- If Revenue Impact, Cost Savings, Impacted Stores, or Impacted Users are blank,
  they are treated as 0 for aggregations, while still being flagged in
  "Data Quality Issues".
- Upcoming milestones are based on Current ETA within 30 days from the latest
  Reporting Period End in the dataset.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from typing import Dict, List, Tuple

import pandas as pd


TEAM_INPUT_SHEET = "Team_Input"

REQUIRED_COLUMNS: List[str] = [
    "Update Cycle ID",
    "Reporting Period Start",
    "Reporting Period End",
    "Product Name",
    "Initiative Name",
    "Quarter",
    "Task Description",
    "Business Benefit",
    "Status",
    "RAG",
    "% Complete",
    "Current ETA",
    "Task Owner",
    "Product Owner",
]

NUMERIC_COLUMNS: List[str] = [
    "% Complete",
    "Revenue Impact",
    "Cost Savings",
    "Impacted Stores",
    "Impacted Users",
]

DATE_COLUMNS: List[str] = [
    "Reporting Period Start",
    "Reporting Period End",
    "Current ETA",
    "Baseline Due Date",
]

OPTIONAL_COLUMN_DEFAULTS: Dict[str, object] = {
    "Revenue Impact": 0.0,
    "Cost Savings": 0.0,
    "Impacted Stores": 0.0,
    "Impacted Users": 0.0,
    "Strategic Priority": "Unspecified",
    "Decision Needed from Leadership?": "No",
    "Baseline Due Date": pd.NaT,
}

RAG_MAP = {
    "green": "Green",
    "g": "Green",
    "amber": "Amber",
    "yellow": "Amber",
    "a": "Amber",
    "red": "Red",
    "r": "Red",
}

STATUS_MAP = {
    "not started": "Not Started",
    "not-started": "Not Started",
    "new": "Not Started",
    "in progress": "In Progress",
    "in-progress": "In Progress",
    "at risk": "At Risk",
    "atrisk": "At Risk",
    "blocked": "Blocked",
    "complete": "Completed",
    "completed": "Completed",
    "done": "Completed",
    "on hold": "On Hold",
    "hold": "On Hold",
    "on-hold": "On Hold",
}

RAG_ORDER = {"Red": 0, "Amber": 1, "Green": 2, "Unknown": 3}


@dataclass
class ValidationResult:
    cleaned_df: pd.DataFrame
    missing_required_columns: List[str]
    issues: pd.DataFrame


def _canonicalize_colname(col: str) -> str:
    return " ".join(str(col).replace("\n", " ").strip().split())


def load_data(input_path: str, sheet_name: str = TEAM_INPUT_SHEET) -> pd.DataFrame:
    """Load Team_Input sheet and normalize column names."""
    df = pd.read_excel(input_path, sheet_name=sheet_name)
    df.columns = [_canonicalize_colname(c) for c in df.columns]

    # Align to canonical required names by normalized key match
    canonical_lookup = {
        _canonicalize_colname(c).lower(): c
        for c in set(REQUIRED_COLUMNS + list(OPTIONAL_COLUMN_DEFAULTS.keys()) + NUMERIC_COLUMNS + DATE_COLUMNS)
    }
    renamed = {}
    for c in df.columns:
        key = _canonicalize_colname(c).lower()
        if key in canonical_lookup:
            renamed[c] = canonical_lookup[key]
    df = df.rename(columns=renamed)
    return df


def validate_data(df: pd.DataFrame) -> ValidationResult:
    """Validate columns, mandatory fields, and build data quality issue log."""
    issues: List[Dict[str, object]] = []

    missing_required_columns = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    for c in missing_required_columns:
        issues.append(
            {
                "Issue Type": "Missing Required Column",
                "Row Number": None,
                "Column": c,
                "Issue": f"Column '{c}' is missing.",
            }
        )

    # Ensure optional columns exist
    for col, default in OPTIONAL_COLUMN_DEFAULTS.items():
        if col not in df.columns:
            df[col] = default

    # Ensure all required columns exist to continue downstream logic safely
    for col in REQUIRED_COLUMNS:
        if col not in df.columns:
            df[col] = pd.NA

    # Trim whitespace for string-like columns
    for col in df.columns:
        if pd.api.types.is_object_dtype(df[col]):
            df[col] = df[col].astype("string").str.strip()

    # Standardize RAG and Status
    def normalize_rag(v: object) -> str:
        if pd.isna(v):
            return "Unknown"
        key = str(v).strip().lower()
        return RAG_MAP.get(key, "Unknown")

    def normalize_status(v: object) -> str:
        if pd.isna(v):
            return "Not Started"
        key = str(v).strip().lower()
        return STATUS_MAP.get(key, "Not Started")

    df["RAG"] = df["RAG"].apply(normalize_rag)
    df["Status"] = df["Status"].apply(normalize_status)

    # Normalize yes/no leadership decision flag
    if "Decision Needed from Leadership?" in df.columns:
        df["Decision Needed from Leadership?"] = (
            df["Decision Needed from Leadership?"]
            .astype("string")
            .str.strip()
            .str.lower()
            .map({"yes": "Yes", "y": "Yes", "true": "Yes", "1": "Yes", "no": "No", "n": "No", "false": "No", "0": "No"})
            .fillna("No")
        )

    # Parse dates
    for col in DATE_COLUMNS:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")

    # Parse numerics safely
    for col in NUMERIC_COLUMNS:
        if col in df.columns:
            raw = df[col]
            numeric = pd.to_numeric(raw, errors="coerce")
            missing_numeric = raw.isna() | (raw.astype("string").str.strip() == "")
            if col in {"Revenue Impact", "Cost Savings", "Impacted Stores", "Impacted Users"}:
                for row_idx in df.index[missing_numeric]:
                    issues.append(
                        {
                            "Issue Type": "Missing Optional Metric",
                            "Row Number": int(row_idx) + 2,
                            "Column": col,
                            "Issue": f"Blank value treated as 0 for rollups.",
                        }
                    )
                numeric = numeric.fillna(0)

            if col == "% Complete":
                numeric = numeric.clip(lower=0, upper=100)

            df[col] = numeric

    # Mandatory field missing checks
    for col in REQUIRED_COLUMNS:
        missing_mask = df[col].isna() | (df[col].astype("string").str.strip() == "")
        for row_idx in df.index[missing_mask]:
            issues.append(
                {
                    "Issue Type": "Missing Mandatory Field",
                    "Row Number": int(row_idx) + 2,  # Excel-style row (header=1)
                    "Column": col,
                    "Issue": f"Mandatory field '{col}' is blank.",
                }
            )

    issues_df = pd.DataFrame(issues)
    if issues_df.empty:
        issues_df = pd.DataFrame(columns=["Issue Type", "Row Number", "Column", "Issue"])

    return ValidationResult(cleaned_df=df, missing_required_columns=missing_required_columns, issues=issues_df)


def build_metrics(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    """Build all dashboard-ready metric tables."""
    latest_reporting_end = df["Reporting Period End"].max()

    kpi = {
        "Total Initiatives": int(df["Initiative Name"].nunique(dropna=True)),
        "Green": int((df["RAG"] == "Green").sum()),
        "Amber + Red": int(df["RAG"].isin(["Amber", "Red"]).sum()),
        "Completed": int((df["Status"] == "Completed").sum()),
        "Total Revenue Impact": float(df["Revenue Impact"].fillna(0).sum()),
        "Total Cost Savings": float(df["Cost Savings"].fillna(0).sum()),
        "Impacted Stores": float(df["Impacted Stores"].fillna(0).sum()),
        "Impacted Users": float(df["Impacted Users"].fillna(0).sum()),
    }
    kpi_df = pd.DataFrame(list(kpi.items()), columns=["KPI", "Value"])

    strategic_priority = (
        df.groupby("Strategic Priority", dropna=False)
        .agg(
            Initiatives=("Initiative Name", "nunique"),
            Green=("RAG", lambda s: (s == "Green").sum()),
            Amber=("RAG", lambda s: (s == "Amber").sum()),
            Red=("RAG", lambda s: (s == "Red").sum()),
            Completed=("Status", lambda s: (s == "Completed").sum()),
            Revenue_Impact=("Revenue Impact", "sum"),
        )
        .reset_index()
        .sort_values("Initiatives", ascending=False)
    )

    product_view = (
        df.groupby("Product Name", dropna=False)
        .agg(
            Initiatives=("Initiative Name", "nunique"),
            Avg_Complete=("% Complete", "mean"),
            Attention_Items=("Status", lambda s: s.isin(["At Risk", "Blocked"]).sum()),
            Red_Items=("RAG", lambda s: (s == "Red").sum()),
            Revenue_Impact=("Revenue Impact", "sum"),
            Cost_Savings=("Cost Savings", "sum"),
        )
        .reset_index()
        .sort_values(["Attention_Items", "Red_Items", "Initiatives"], ascending=[False, False, False])
    )

    timeline_df = df.copy()
    timeline_df["ETA Month"] = timeline_df["Current ETA"].dt.to_period("M").astype("string")
    roadmap_quarter_month = (
        timeline_df.groupby(["Quarter", "ETA Month"], dropna=False)
        .agg(
            Initiatives=("Initiative Name", "nunique"),
            Completed=("Status", lambda s: (s == "Completed").sum()),
            Attention_Items=("Status", lambda s: s.isin(["At Risk", "Blocked"]).sum()),
        )
        .reset_index()
        .sort_values(["Quarter", "ETA Month"])
    )

    risk_escalation = df[
        (df["RAG"] == "Red") | (df["Decision Needed from Leadership?"] == "Yes")
    ].copy()

    risk_escalation["RAG Rank"] = risk_escalation["RAG"].map(RAG_ORDER).fillna(3)
    risk_escalation = risk_escalation.sort_values(["RAG Rank", "Current ETA"], ascending=[True, True])
    risk_escalation = risk_escalation.drop(columns=["RAG Rank"])

    top_red_blocked = df[(df["RAG"] == "Red") | (df["Status"] == "Blocked")].copy()
    top_red_blocked["RAG Rank"] = top_red_blocked["RAG"].map(RAG_ORDER).fillna(3)
    top_red_blocked = top_red_blocked.sort_values(["RAG Rank", "Current ETA"], ascending=[True, True]).drop(columns=["RAG Rank"])

    leadership_decisions = df[df["Decision Needed from Leadership?"] == "Yes"].copy()
    leadership_decisions["RAG Rank"] = leadership_decisions["RAG"].map(RAG_ORDER).fillna(3)
    leadership_decisions = leadership_decisions.sort_values(["RAG Rank", "Current ETA"], ascending=[True, True]).drop(columns=["RAG Rank"])

    if pd.isna(latest_reporting_end):
        upcoming_milestones = df.iloc[0:0].copy()
    else:
        window_end = latest_reporting_end + pd.Timedelta(days=30)
        upcoming_milestones = df[
            (df["Current ETA"].notna())
            & (df["Current ETA"] >= latest_reporting_end)
            & (df["Current ETA"] <= window_end)
        ].copy()
        upcoming_milestones = upcoming_milestones.sort_values("Current ETA")

    slippage = df[df["Baseline Due Date"].notna() & df["Current ETA"].notna()].copy()
    slippage["Slip (Days)"] = (slippage["Current ETA"] - slippage["Baseline Due Date"]).dt.days
    slippage = slippage.sort_values("Slip (Days)", ascending=False)

    progress_trend = (
        df.groupby("Update Cycle ID", dropna=False)
        .agg(
            Initiative_Count=("Initiative Name", "nunique"),
            Avg_Percent_Complete=("% Complete", "mean"),
            Green=("RAG", lambda s: (s == "Green").sum()),
            Amber=("RAG", lambda s: (s == "Amber").sum()),
            Red=("RAG", lambda s: (s == "Red").sum()),
            Attention_Items=("Status", lambda s: s.isin(["At Risk", "Blocked"]).sum()),
        )
        .reset_index()
    )

    return {
        "kpi": kpi_df,
        "strategic_priority": strategic_priority,
        "product_view": product_view,
        "roadmap_quarter_month": roadmap_quarter_month,
        "risk_escalation": risk_escalation,
        "top_red_blocked": top_red_blocked,
        "leadership_decisions": leadership_decisions,
        "upcoming_milestones": upcoming_milestones,
        "slippage": slippage,
        "progress_trend": progress_trend,
    }


def _autofit_worksheet(worksheet, dataframe: pd.DataFrame, start_row: int = 0, start_col: int = 0) -> None:
    for idx, col in enumerate(dataframe.columns):
        max_len = max(
            len(str(col)),
            dataframe[col].astype("string").fillna("").map(len).max() if not dataframe.empty else 0,
        )
        worksheet.set_column(start_col + idx, start_col + idx, min(max_len + 2, 40))


def create_excel_dashboard(output_path: str, validated: ValidationResult, metrics: Dict[str, pd.DataFrame]) -> None:
    """Create formatted Excel workbook with charts and executive tabs."""
    df = validated.cleaned_df

    with pd.ExcelWriter(output_path, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as writer:
        workbook = writer.book

        title_fmt = workbook.add_format({"bold": True, "font_size": 14, "font_color": "#0B1F3A"})
        header_fmt = workbook.add_format({"bold": True, "bg_color": "#DCE6F1", "border": 1})
        money_fmt = workbook.add_format({"num_format": "$#,##0", "border": 1})
        number_fmt = workbook.add_format({"num_format": "#,##0", "border": 1})
        pct_fmt = workbook.add_format({"num_format": "0.0%", "border": 1})

        # Sheet 1: Executive Summary
        summary_name = "Executive Summary"
        ws = workbook.add_worksheet(summary_name)
        writer.sheets[summary_name] = ws

        ws.write(0, 0, "CEO Executive Summary", title_fmt)
        metrics["kpi"].to_excel(writer, sheet_name=summary_name, startrow=2, startcol=0, index=False)
        ws.set_row(2, None, header_fmt)
        _autofit_worksheet(ws, metrics["kpi"], start_row=2, start_col=0)

        # Strategic Priority breakdown section
        ws.write(2, 4, "Strategic Priority Breakdown", header_fmt)
        metrics["strategic_priority"].to_excel(writer, sheet_name=summary_name, startrow=3, startcol=4, index=False)
        ws.set_row(3, None, header_fmt)
        _autofit_worksheet(ws, metrics["strategic_priority"], start_row=3, start_col=4)

        # Chart: Strategic priority initiatives
        if not metrics["strategic_priority"].empty:
            chart = workbook.add_chart({"type": "column"})
            chart.add_series(
                {
                    "name": "Initiatives",
                    "categories": [summary_name, 4, 4, 3 + len(metrics["strategic_priority"]), 4],
                    "values": [summary_name, 4, 5, 3 + len(metrics["strategic_priority"]), 5],
                }
            )
            chart.set_title({"name": "Initiatives by Strategic Priority"})
            chart.set_legend({"none": True})
            ws.insert_chart("L4", chart)

        # Sheet 2: Product View
        product_sheet = "Product View"
        metrics["product_view"].to_excel(writer, sheet_name=product_sheet, startrow=1, startcol=0, index=False)
        ws2 = writer.sheets[product_sheet]
        ws2.write(0, 0, "Product-wise Performance", title_fmt)
        ws2.set_row(1, None, header_fmt)
        _autofit_worksheet(ws2, metrics["product_view"], start_row=1, start_col=0)

        if not metrics["product_view"].empty:
            chart2 = workbook.add_chart({"type": "bar"})
            chart2.add_series(
                {
                    "name": "Attention Items",
                    "categories": [product_sheet, 2, 0, 1 + len(metrics["product_view"]), 0],
                    "values": [product_sheet, 2, 3, 1 + len(metrics["product_view"]), 3],
                }
            )
            chart2.set_title({"name": "Attention Items by Product"})
            ws2.insert_chart("I2", chart2)

        # Sheet 3: Risk & Escalation
        risk_sheet = "Risk & Escalation"
        ws3 = workbook.add_worksheet(risk_sheet)
        writer.sheets[risk_sheet] = ws3
        ws3.write(0, 0, "Risk & Escalation", title_fmt)

        ws3.write(2, 0, "Leadership Attention Items (RAG Red or Decision Needed)", header_fmt)
        metrics["risk_escalation"].to_excel(writer, sheet_name=risk_sheet, startrow=3, startcol=0, index=False)
        if len(metrics["risk_escalation"]) > 0:
            ws3.set_row(3, None, header_fmt)
            _autofit_worksheet(ws3, metrics["risk_escalation"], start_row=3, start_col=0)

        start = 6 + len(metrics["risk_escalation"])
        ws3.write(start, 0, "Top Red or Blocked Initiatives", header_fmt)
        metrics["top_red_blocked"].to_excel(writer, sheet_name=risk_sheet, startrow=start + 1, startcol=0, index=False)

        start2 = start + 4 + len(metrics["top_red_blocked"])
        ws3.write(start2, 0, "Leadership Decisions Needed", header_fmt)
        metrics["leadership_decisions"].to_excel(writer, sheet_name=risk_sheet, startrow=start2 + 1, startcol=0, index=False)

        # Sheet 4: Timeline
        timeline_sheet = "Timeline"
        ws4 = workbook.add_worksheet(timeline_sheet)
        writer.sheets[timeline_sheet] = ws4
        ws4.write(0, 0, "Roadmap Timeline", title_fmt)

        ws4.write(2, 0, "Quarter / Month Roadmap View", header_fmt)
        metrics["roadmap_quarter_month"].to_excel(writer, sheet_name=timeline_sheet, startrow=3, startcol=0, index=False)
        if len(metrics["roadmap_quarter_month"]) > 0:
            ws4.set_row(3, None, header_fmt)
            _autofit_worksheet(ws4, metrics["roadmap_quarter_month"], start_row=3, start_col=0)

        tr_start = 6 + len(metrics["roadmap_quarter_month"])
        ws4.write(tr_start, 0, "Progress Trend by Update Cycle ID", header_fmt)
        metrics["progress_trend"].to_excel(writer, sheet_name=timeline_sheet, startrow=tr_start + 1, startcol=0, index=False)

        up_start = tr_start + 4 + len(metrics["progress_trend"])
        ws4.write(up_start, 0, "Upcoming Milestones (Next 30 Days)", header_fmt)
        metrics["upcoming_milestones"].to_excel(writer, sheet_name=timeline_sheet, startrow=up_start + 1, startcol=0, index=False)

        sl_start = up_start + 4 + len(metrics["upcoming_milestones"])
        ws4.write(sl_start, 0, "Slippage View (Baseline Due Date vs Current ETA)", header_fmt)
        metrics["slippage"].to_excel(writer, sheet_name=timeline_sheet, startrow=sl_start + 1, startcol=0, index=False)

        # Chart: Progress trend average completion
        if not metrics["progress_trend"].empty:
            chart3 = workbook.add_chart({"type": "line"})
            n = len(metrics["progress_trend"])
            chart3.add_series(
                {
                    "name": "Avg % Complete",
                    "categories": [timeline_sheet, tr_start + 2, 0, tr_start + 1 + n, 0],
                    "values": [timeline_sheet, tr_start + 2, 2, tr_start + 1 + n, 2],
                }
            )
            chart3.set_title({"name": "Progress Trend"})
            ws4.insert_chart("J3", chart3)

        # Sheet 5: Data Quality Issues
        dq_sheet = "Data Quality Issues"
        validated.issues.to_excel(writer, sheet_name=dq_sheet, startrow=1, startcol=0, index=False)
        ws5 = writer.sheets[dq_sheet]
        ws5.write(0, 0, "Data Quality Issues", title_fmt)
        ws5.set_row(1, None, header_fmt)
        _autofit_worksheet(ws5, validated.issues, start_row=1, start_col=0)

        # Raw data table appended for transparency (optional useful context)
        raw_sheet = "_Cleaned_Data"
        df.to_excel(writer, sheet_name=raw_sheet, index=False)

        # Improve numeric format presentation in KPI table
        for idx, row in metrics["kpi"].iterrows():
            excel_row = 3 + idx
            k = row["KPI"]
            v = row["Value"]
            if k in {"Total Revenue Impact", "Total Cost Savings"}:
                ws.write_number(excel_row, 1, float(v), money_fmt)
            elif k in {"Impacted Stores", "Impacted Users", "Green", "Amber + Red", "Completed", "Total Initiatives"}:
                ws.write_number(excel_row, 1, float(v), number_fmt)

        # Percentage format on product view and trend
        if "Avg_Complete" in metrics["product_view"].columns:
            col_idx = metrics["product_view"].columns.get_loc("Avg_Complete")
            ws2.set_column(col_idx, col_idx, 14, pct_fmt)
        if "Avg_Percent_Complete" in metrics["progress_trend"].columns:
            col_idx_t = metrics["progress_trend"].columns.get_loc("Avg_Percent_Complete")
            ws4.set_column(col_idx_t, col_idx_t, 20, pct_fmt)


def export_outputs(input_path: str, output_path: str) -> Tuple[pd.DataFrame, ValidationResult, Dict[str, pd.DataFrame]]:
    """Orchestrate full pipeline and return intermediate outputs."""
    raw_df = load_data(input_path)
    validated = validate_data(raw_df)
    metrics = build_metrics(validated.cleaned_df)
    create_excel_dashboard(output_path, validated, metrics)
    return raw_df, validated, metrics


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate CEO Executive Dashboard from Team_Input sheet.")
    parser.add_argument("--input", required=True, help="Input Excel workbook path")
    parser.add_argument("--output", default="CEO_Executive_Dashboard.xlsx", help="Output dashboard workbook path")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    _, validated, metrics = export_outputs(args.input, args.output)

    print(f"Dashboard generated: {args.output}")
    print(f"Rows processed: {len(validated.cleaned_df)}")
    print(f"Data quality issues: {len(validated.issues)}")
    print(f"Risk & escalation rows: {len(metrics['risk_escalation'])}")


if __name__ == "__main__":
    main()
