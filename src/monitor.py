"""Daily Limit & Threshold Monitor.

Reads daily counterparty exposure data and approved limit data, runs control
checks, computes utilization and day-over-day movement, classifies rows as
Green/Amber/Red (with per-desk threshold overrides), generates escalation
comments, and exports CSV, JSON audit, and formatted Excel reports.

Run from the project root:
    python src/monitor.py
    python src/monitor.py --date 2026-12-03
    python src/monitor.py --config config.json --output-dir output
"""

import argparse
from datetime import datetime, timezone
import json
import logging
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

# Fallback defaults used if functions are called directly without a config dict
DEFAULT_AMBER_THRESHOLD = 80.0
DEFAULT_RED_THRESHOLD = 100.0
STABLE_BAND_PCT = 2.0
UNUSUAL_JUMP_PCT = 50.0

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG_PATH = PROJECT_ROOT / "config.json"

REPORT_COLUMNS = [
    "date",
    "desk",
    "counterparty",
    "exposure_amount",
    "limit_amount",
    "utilization_pct",
    "dod_change_amount",
    "dod_change_pct",
    "trend",
    "status",
    "comment",
]

DQ_COLUMNS = [
    "check_name",
    "severity",
    "date",
    "desk",
    "counterparty",
    "details",
]

# Excel styling palette (classic muted RAG fills)
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")
BOLD_FONT = Font(bold=True)
TITLE_FONT = Font(bold=True, size=14, color="1F4E78")

STATUS_STYLES = {
    "Red": (
        PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
        Font(bold=True, color="9C0006"),
    ),
    "Amber": (
        PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"),
        Font(bold=True, color="9C6500"),
    ),
    "Green": (
        PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
        Font(bold=True, color="006100"),
    ),
}


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse optional CLI arguments for report date, config path, and output dir."""
    parser = argparse.ArgumentParser(
        description="Monitor daily counterparty exposures against risk limits."
    )
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        help="Optional single business date to report (YYYY-MM-DD).",
    )
    parser.add_argument(
        "--config",
        type=str,
        default=str(DEFAULT_CONFIG_PATH),
        help="Path to config JSON file (default: config.json).",
    )
    parser.add_argument(
        "--output-dir",
        type=str,
        default=None,
        help="Override output directory from config.",
    )
    return parser.parse_args(argv)


def _resolve_path(raw_path: str | Path, base_dir: Path = PROJECT_ROOT) -> Path:
    """Resolve a path relative to the project root if it is not already absolute."""
    path = Path(raw_path)
    return path if path.is_absolute() else (base_dir / path)


def _display_path(path: Path) -> str:
    """Return a clean relative path string when inside the project root."""
    try:
        return str(path.resolve().relative_to(PROJECT_ROOT.resolve()))
    except ValueError:
        return str(path)


def load_config(config_path: Path = DEFAULT_CONFIG_PATH) -> dict[str, Any]:
    """Load threshold, path, and run settings from a JSON configuration file."""
    with config_path.open("r", encoding="utf-8") as fh:
        config = json.load(fh)
    return config


def setup_logging(output_dir: Path) -> logging.Logger:
    """Configure console and file logging (output/run_log.txt) with timestamps."""
    output_dir.mkdir(parents=True, exist_ok=True)
    log_path = output_dir / "run_log.txt"

    logger = logging.getLogger("limit_monitor")
    logger.setLevel(logging.INFO)
    logger.propagate = False

    # Clear existing handlers so repeated runs in the same process do not duplicate lines
    logger.handlers.clear()

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)

    file_handler = logging.FileHandler(log_path, mode="w", encoding="utf-8")
    file_handler.setFormatter(formatter)

    logger.addHandler(console_handler)
    logger.addHandler(file_handler)
    return logger


def load_data(
    exposures_path: Path,
    limits_path: Path,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load the daily exposures CSV and counterparty limits CSV into DataFrames."""
    exposures_df = pd.read_csv(exposures_path)
    limits_df = pd.read_csv(limits_path)
    return exposures_df, limits_df


def _make_dq_record(
    check_name: str,
    severity: str,
    date: Any,
    desk: Any,
    counterparty: Any,
    details: str,
) -> dict[str, str]:
    """Build a normalized dictionary row for the data quality report."""
    return {
        "check_name": check_name,
        "severity": severity,
        "date": "" if pd.isna(date) else str(date),
        "desk": "" if pd.isna(desk) else str(desk),
        "counterparty": "" if pd.isna(counterparty) else str(counterparty),
        "details": details,
    }


def validate_data(
    exposures_df: pd.DataFrame,
    limits_df: pd.DataFrame,
    logger: logging.Logger | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame, list[dict[str, str]], list[dict[str, str]]]:
    """Run data control checks on limits and exposures.

    Checks performed:
    - Missing values in limits or exposures (excluded)
    - Zero or negative limits (excluded)
    - Negative exposures (excluded)
    - Duplicate (desk, counterparty) limits or (date, desk, counterparty) exposures (excluded)
    - Exposures with no matching limit (excluded)
    - Missing date gaps per counterparty across the date range (flagged as WARNING)

    Returns (clean_exposures, clean_limits, dq_issues, excluded_records).
    """
    log = logger or logging.getLogger("limit_monitor")
    dq_issues: list[dict[str, str]] = []
    excluded_records: list[dict[str, str]] = []

    clean_limits = limits_df.copy()
    clean_exposures = exposures_df.copy()

    # 1. Missing values in limits
    missing_limits_mask = clean_limits.isna().any(axis=1)
    if missing_limits_mask.any():
        for _, row in clean_limits[missing_limits_mask].iterrows():
            msg = f"Limit row has missing value(s): limit_amount={row['limit_amount']}"
            log.error("[missing_value] %s | desk=%s, counterparty=%s", msg, row["desk"], row["counterparty"])
            dq_issues.append(_make_dq_record("missing_value", "ERROR", "", row["desk"], row["counterparty"], msg))
            excluded_records.append(
                {
                    "source": "limits",
                    "reason": "missing_value",
                    "date": "",
                    "desk": str(row["desk"]),
                    "counterparty": str(row["counterparty"]),
                    "details": msg,
                }
            )
        clean_limits = clean_limits[~missing_limits_mask].copy()

    # 2. Zero or negative limits
    non_pos_mask = clean_limits["limit_amount"] <= 0
    if non_pos_mask.any():
        for _, row in clean_limits[non_pos_mask].iterrows():
            msg = f"Non-positive limit_amount={row['limit_amount']} (must be > 0)."
            log.error("[non_positive_limit] %s | desk=%s, counterparty=%s", msg, row["desk"], row["counterparty"])
            dq_issues.append(_make_dq_record("non_positive_limit", "ERROR", "", row["desk"], row["counterparty"], msg))
            excluded_records.append(
                {
                    "source": "limits",
                    "reason": "non_positive_limit",
                    "date": "",
                    "desk": str(row["desk"]),
                    "counterparty": str(row["counterparty"]),
                    "details": msg,
                }
            )
        clean_limits = clean_limits[~non_pos_mask].copy()

    # 3. Duplicate (desk, counterparty) rows in limits
    dup_limits_mask = clean_limits.duplicated(subset=["desk", "counterparty"], keep="first")
    if dup_limits_mask.any():
        for _, row in clean_limits[dup_limits_mask].iterrows():
            msg = "Duplicate limit row for (desk, counterparty); kept first occurrence and excluded duplicate."
            log.error("[duplicate_record] %s | desk=%s, counterparty=%s", msg, row["desk"], row["counterparty"])
            dq_issues.append(_make_dq_record("duplicate_record", "ERROR", "", row["desk"], row["counterparty"], msg))
            excluded_records.append(
                {
                    "source": "limits",
                    "reason": "duplicate_record",
                    "date": "",
                    "desk": str(row["desk"]),
                    "counterparty": str(row["counterparty"]),
                    "details": msg,
                }
            )
        clean_limits = clean_limits[~dup_limits_mask].copy()

    # Capture all known dates before exclusions so missing-date gaps are detected accurately
    all_dates = sorted(clean_exposures["date"].dropna().astype(str).unique().tolist())

    # 4. Missing values in exposures
    missing_exp_mask = clean_exposures.isna().any(axis=1)
    if missing_exp_mask.any():
        for _, row in clean_exposures[missing_exp_mask].iterrows():
            msg = f"Exposure row has missing value(s): exposure_amount={row['exposure_amount']}."
            log.error(
                "[missing_value] %s | date=%s, desk=%s, counterparty=%s",
                msg,
                row["date"],
                row["desk"],
                row["counterparty"],
            )
            dq_issues.append(
                _make_dq_record("missing_value", "ERROR", row["date"], row["desk"], row["counterparty"], msg)
            )
            excluded_records.append(
                {
                    "source": "exposures",
                    "reason": "missing_value",
                    "date": str(row["date"]),
                    "desk": str(row["desk"]),
                    "counterparty": str(row["counterparty"]),
                    "details": msg,
                }
            )
        clean_exposures = clean_exposures[~missing_exp_mask].copy()

    # 5. Negative exposures
    neg_exp_mask = clean_exposures["exposure_amount"] < 0
    if neg_exp_mask.any():
        for _, row in clean_exposures[neg_exp_mask].iterrows():
            msg = f"Negative exposure_amount={row['exposure_amount']} is invalid."
            log.error(
                "[negative_exposure] %s | date=%s, desk=%s, counterparty=%s",
                msg,
                row["date"],
                row["desk"],
                row["counterparty"],
            )
            dq_issues.append(
                _make_dq_record("negative_exposure", "ERROR", row["date"], row["desk"], row["counterparty"], msg)
            )
            excluded_records.append(
                {
                    "source": "exposures",
                    "reason": "negative_exposure",
                    "date": str(row["date"]),
                    "desk": str(row["desk"]),
                    "counterparty": str(row["counterparty"]),
                    "details": msg,
                }
            )
        clean_exposures = clean_exposures[~neg_exp_mask].copy()

    # 6. Duplicate (date, desk, counterparty) rows in exposures
    dup_exp_mask = clean_exposures.duplicated(subset=["date", "desk", "counterparty"], keep="first")
    if dup_exp_mask.any():
        for _, row in clean_exposures[dup_exp_mask].iterrows():
            msg = "Duplicate exposure row for (date, desk, counterparty); kept first occurrence and excluded duplicate."
            log.error(
                "[duplicate_record] %s | date=%s, desk=%s, counterparty=%s",
                msg,
                row["date"],
                row["desk"],
                row["counterparty"],
            )
            dq_issues.append(
                _make_dq_record("duplicate_record", "ERROR", row["date"], row["desk"], row["counterparty"], msg)
            )
            excluded_records.append(
                {
                    "source": "exposures",
                    "reason": "duplicate_record",
                    "date": str(row["date"]),
                    "desk": str(row["desk"]),
                    "counterparty": str(row["counterparty"]),
                    "details": msg,
                }
            )
        clean_exposures = clean_exposures[~dup_exp_mask].copy()

    # 7. Unmapped counterparties (exposure desk + counterparty has no matching limit)
    valid_keys = clean_limits[["desk", "counterparty"]].drop_duplicates()
    key_check = clean_exposures.merge(
        valid_keys,
        on=["desk", "counterparty"],
        how="left",
        indicator=True,
    )
    unmatched = key_check[key_check["_merge"] == "left_only"]
    if not unmatched.empty:
        for _, row in unmatched.iterrows():
            msg = f"No matching limit found for ({row['desk']}, {row['counterparty']}); exposure={row['exposure_amount']}."
            log.error(
                "[unmapped_counterparty] %s | date=%s, desk=%s, counterparty=%s",
                msg,
                row["date"],
                row["desk"],
                row["counterparty"],
            )
            dq_issues.append(
                _make_dq_record("unmapped_counterparty", "ERROR", row["date"], row["desk"], row["counterparty"], msg)
            )
            excluded_records.append(
                {
                    "source": "exposures",
                    "reason": "unmapped_counterparty",
                    "date": str(row["date"]),
                    "desk": str(row["desk"]),
                    "counterparty": str(row["counterparty"]),
                    "details": msg,
                }
            )
        clean_exposures = key_check[key_check["_merge"] == "both"].drop(columns=["_merge"]).copy()

    # 8. Missing date gaps per counterparty across the business date series
    if all_dates and not clean_limits.empty:
        present_keys = set(
            zip(
                clean_exposures["date"].astype(str),
                clean_exposures["desk"].astype(str),
                clean_exposures["counterparty"].astype(str),
            )
        )
        for _, limit_row in clean_limits.iterrows():
            desk = str(limit_row["desk"])
            counterparty = str(limit_row["counterparty"])
            for day in all_dates:
                if (day, desk, counterparty) not in present_keys:
                    msg = f"Missing valid exposure record on {day} in {len(all_dates)}-day series."
                    log.warning(
                        "[missing_date_gap] %s | date=%s, desk=%s, counterparty=%s",
                        msg,
                        day,
                        desk,
                        counterparty,
                    )
                    dq_issues.append(
                        _make_dq_record("missing_date_gap", "WARNING", day, desk, counterparty, msg)
                    )

    if not dq_issues:
        log.info("All control checks passed with zero data quality issues.")

    return (
        clean_exposures.reset_index(drop=True),
        clean_limits.reset_index(drop=True),
        dq_issues,
        excluded_records,
    )


def calculate_utilization(merged_df: pd.DataFrame) -> pd.DataFrame:
    """Calculate limit utilization as a percentage: (exposure / limit) * 100."""
    df = merged_df.copy()
    df["utilization_pct"] = (df["exposure_amount"] / df["limit_amount"] * 100.0).round(2)
    return df


def analyze_movements(
    df: pd.DataFrame,
    stable_band_pct: float = STABLE_BAND_PCT,
    unusual_jump_pct: float = UNUSUAL_JUMP_PCT,
    logger: logging.Logger | None = None,
) -> tuple[pd.DataFrame, list[dict[str, str]]]:
    """Compute day-over-day exposure changes, trend labels, and unusual jump flags.

    - dod_change_amount: exposure minus previous valid day's exposure
    - dod_change_pct: percentage change vs previous valid day
    - trend: 'worsening' (> +stable_band_pct), 'improving' (< -stable_band_pct),
             'stable' (within band), or 'N/A' on the first available day
    - Flags |dod_change_pct| > unusual_jump_pct as 'unusual_movement' warnings
    """
    log = logger or logging.getLogger("limit_monitor")
    result = df.sort_values(by=["desk", "counterparty", "date"]).copy()

    prev_exposure = result.groupby(["desk", "counterparty"])["exposure_amount"].shift(1)
    result["dod_change_amount"] = (result["exposure_amount"] - prev_exposure).round(2)

    # Guard against division by zero if prior exposure was 0
    valid_prev = prev_exposure.notna() & (prev_exposure > 0)
    result["dod_change_pct"] = pd.Series(pd.NA, index=result.index, dtype="Float64")
    result.loc[valid_prev, "dod_change_pct"] = (
        (result.loc[valid_prev, "dod_change_amount"] / prev_exposure.loc[valid_prev]) * 100.0
    ).round(2)

    def _classify_trend(pct: Any) -> str:
        if pd.isna(pct):
            return "N/A"
        if pct > stable_band_pct:
            return "worsening"
        if pct < -stable_band_pct:
            return "improving"
        return "stable"

    result["trend"] = result["dod_change_pct"].apply(_classify_trend)

    movement_issues: list[dict[str, str]] = []
    for _, row in result.iterrows():
        pct = row["dod_change_pct"]
        if pd.notna(pct) and abs(float(pct)) > unusual_jump_pct:
            amt = float(row["dod_change_amount"])
            msg = (
                f"Unusual day-over-day movement of {float(pct):+.2f}% "
                f"({amt:+,.2f}); flagged for analyst review."
            )
            log.warning(
                "[unusual_movement] %s | date=%s, desk=%s, counterparty=%s",
                msg,
                row["date"],
                row["desk"],
                row["counterparty"],
            )
            movement_issues.append(
                _make_dq_record(
                    "unusual_movement",
                    "WARNING",
                    row["date"],
                    row["desk"],
                    row["counterparty"],
                    msg,
                )
            )

    return result.reset_index(drop=True), movement_issues


def get_thresholds_for_desk(
    desk: str,
    config: dict[str, Any] | None = None,
) -> tuple[float, float]:
    """Return (amber_threshold, red_threshold) for a desk, applying any override."""
    if not config:
        return DEFAULT_AMBER_THRESHOLD, DEFAULT_RED_THRESHOLD

    defaults = config.get("default_thresholds", {})
    base_amber = float(defaults.get("amber", DEFAULT_AMBER_THRESHOLD))
    base_red = float(defaults.get("red", DEFAULT_RED_THRESHOLD))

    desk_overrides = config.get("desk_thresholds", {}).get(desk, {})
    amber = float(desk_overrides.get("amber", base_amber))
    red = float(desk_overrides.get("red", base_red))
    return amber, red


def assign_status(
    df: pd.DataFrame,
    config: dict[str, Any] | None = None,
) -> pd.DataFrame:
    """Assign Green, Amber, or Red status using default and per-desk thresholds.

    Boundary rule:
    - Green: utilization < amber_threshold
    - Amber: amber_threshold <= utilization <= red_threshold
    - Red:   utilization > red_threshold
    """
    result = df.copy()

    def _classify_row(row: pd.Series) -> str:
        amber, red = get_thresholds_for_desk(str(row["desk"]), config)
        util = float(row["utilization_pct"])
        if util > red:
            return "Red"
        if util >= amber:
            return "Amber"
        return "Green"

    result["status"] = result.apply(_classify_row, axis=1)
    return result


def _format_millions(amount: float) -> str:
    """Format dollar values cleanly (e.g., 5,600,000 -> '5.6M')."""
    if abs(amount) >= 1_000_000:
        return f"{amount / 1_000_000:.1f}M"
    return f"{amount:,.0f}"


def _ordinal(n: int) -> str:
    """Convert an integer like 2 or 3 into '2nd' or '3rd'."""
    if 11 <= (n % 100) <= 13:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


def generate_comment(
    df: pd.DataFrame,
    config: dict[str, Any] | None = None,
) -> pd.DataFrame:
    """Add an escalation comment for every Amber and Red row.

    Tracks consecutive business days each counterparty has stayed in Amber/Red
    (or in Red breach) and appends a streak note when the streak is 2+ days.
    """
    sorted_df = df.sort_values(by=["desk", "counterparty", "date"]).copy()

    comments: list[str] = []
    alert_streak: dict[tuple[str, str], int] = {}
    breach_streak: dict[tuple[str, str], int] = {}

    for _, row in sorted_df.iterrows():
        desk = str(row["desk"])
        counterparty = str(row["counterparty"])
        key = (desk, counterparty)
        status = str(row["status"])
        util = float(row["utilization_pct"])
        exp_str = _format_millions(float(row["exposure_amount"]))
        lim_str = _format_millions(float(row["limit_amount"]))
        _, red_threshold = get_thresholds_for_desk(desk, config)

        if status == "Green":
            alert_streak[key] = 0
            breach_streak[key] = 0
            comments.append("")
            continue

        alert_streak[key] = alert_streak.get(key, 0) + 1

        if status == "Red":
            breach_streak[key] = breach_streak.get(key, 0) + 1
            excess_pct = util - red_threshold
            comment = (
                f"{counterparty} ({desk} desk) breached limit by "
                f"{excess_pct:.1f}% on {row['date']}. "
                f"Exposure {exp_str} vs limit {lim_str}. Escalate to desk head."
            )
            if breach_streak[key] >= 2:
                comment += f" ({_ordinal(breach_streak[key])} consecutive day in breach)"
            elif alert_streak[key] >= 2:
                comment += f" ({_ordinal(alert_streak[key])} consecutive day in Amber/Red)"
            comments.append(comment)
        else:
            breach_streak[key] = 0
            comment = (
                f"{counterparty} ({desk} desk) is at "
                f"{util:.1f}% of limit on {row['date']}. "
                f"Exposure {exp_str} vs limit {lim_str}. Monitor closely."
            )
            if alert_streak[key] >= 2:
                comment += f" ({_ordinal(alert_streak[key])} consecutive day in Amber/Red)"
            comments.append(comment)

    sorted_df["comment"] = comments
    return sorted_df.sort_values(by=["date", "desk", "counterparty"]).reset_index(drop=True)


def build_escalation_df(df: pd.DataFrame) -> pd.DataFrame:
    """Filter to Amber and Red rows sorted with Red first, then highest utilization."""
    escalation_df = df[df["status"].isin(["Red", "Amber"])].copy()
    status_priority = {"Red": 0, "Amber": 1}
    escalation_df["_priority"] = escalation_df["status"].map(status_priority)
    escalation_df = (
        escalation_df.sort_values(
            by=["_priority", "utilization_pct"],
            ascending=[True, False],
        )
        .drop(columns=["_priority"])
        .reset_index(drop=True)
    )
    return escalation_df


def _style_worksheet_table(
    ws: Any,
    df: pd.DataFrame,
    currency_cols: set[str],
    pct_cols: set[str],
    status_col_name: str | None = "status",
    wrap_cols: set[str] | None = None,
) -> None:
    """Write a DataFrame to an openpyxl worksheet with professional formatting."""
    wrap_cols = wrap_cols or set()
    columns = list(df.columns)

    # Header row
    ws.append(columns)
    for col_idx in range(1, len(columns) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"

    # Data rows
    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        for col_idx, col_name in enumerate(columns, start=1):
            val = row[col_name]
            cell = ws.cell(row=row_idx, column=col_idx)

            if pd.isna(val):
                cell.value = None
            elif col_name in pct_cols:
                # Store percentages as decimals so native Excel 0.00% format works cleanly
                cell.value = float(val) / 100.0
                cell.number_format = "0.00%"
            elif col_name in currency_cols:
                cell.value = float(val)
                cell.number_format = "#,##0.00"
            else:
                cell.value = val

            if status_col_name and col_name == status_col_name and str(val) in STATUS_STYLES:
                fill, font = STATUS_STYLES[str(val)]
                cell.fill = fill
                cell.font = font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name in wrap_cols:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    # Auto-fit column widths with reasonable caps
    for col_idx, col_name in enumerate(columns, start=1):
        max_len = len(str(col_name))
        for cell_val in df[col_name]:
            if pd.notna(cell_val):
                max_len = max(max_len, len(str(cell_val)))
        width = min(max(max_len + 4, 12), 55 if col_name in wrap_cols else 24)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def export_excel_report(
    report_df: pd.DataFrame,
    escalation_df: pd.DataFrame,
    dq_df: pd.DataFrame,
    output_dir: Path,
    report_date: str | None = None,
    run_timestamp: str = "",
) -> Path:
    """Create output/risk_report.xlsx with Summary, Escalation List, Full Report, Data Quality."""
    wb = Workbook()

    # 1. Summary sheet
    ws_summary = wb.active
    ws_summary.title = "Summary"

    if report_date:
        date_label = report_date
    elif not report_df.empty:
        date_label = f"{report_df['date'].min()} to {report_df['date'].max()}"
    else:
        date_label = "N/A"

    ws_summary["A1"] = "Daily Limit & Threshold Monitoring Summary"
    ws_summary["A1"].font = TITLE_FONT
    ws_summary["A2"] = "Report Date Scope"
    ws_summary["B2"] = date_label
    ws_summary["A3"] = "Generated (UTC)"
    ws_summary["B3"] = run_timestamp or datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    ws_summary["A2"].font = BOLD_FONT
    ws_summary["A3"].font = BOLD_FONT

    # Status counts table
    counts = report_df["status"].value_counts() if not report_df.empty else pd.Series(dtype=int)
    ws_summary["A5"] = "Status Breakdown"
    ws_summary["A5"].font = BOLD_FONT

    ws_summary["A6"] = "Status"
    ws_summary["B6"] = "Row Count"
    for col_letter in ("A", "B"):
        ws_summary[f"{col_letter}6"].font = HEADER_FONT
        ws_summary[f"{col_letter}6"].fill = HEADER_FILL

    status_rows = [
        ("Green", int(counts.get("Green", 0))),
        ("Amber", int(counts.get("Amber", 0))),
        ("Red", int(counts.get("Red", 0))),
        ("Total", len(report_df)),
    ]
    for offset, (status_name, count_val) in enumerate(status_rows, start=7):
        s_cell = ws_summary.cell(row=offset, column=1, value=status_name)
        c_cell = ws_summary.cell(row=offset, column=2, value=count_val)
        c_cell.number_format = "#,##0"
        if status_name in STATUS_STYLES:
            fill, font = STATUS_STYLES[status_name]
            s_cell.fill = fill
            s_cell.font = font
        elif status_name == "Total":
            s_cell.font = BOLD_FONT
            c_cell.font = BOLD_FONT

    # Top 3 worst breaches table
    ws_summary["A12"] = "Top 3 Worst Breaches"
    ws_summary["A12"].font = BOLD_FONT

    breach_headers = ["Date", "Desk", "Counterparty", "Exposure", "Limit", "Utilization", "Status"]
    for idx, header in enumerate(breach_headers, start=1):
        cell = ws_summary.cell(row=13, column=idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL

    breaches = (
        report_df[report_df["status"] == "Red"]
        .sort_values(by="utilization_pct", ascending=False)
        .head(3)
    )
    if breaches.empty:
        ws_summary.cell(row=14, column=1, value="No Red limit breaches in scope.")
    else:
        for row_idx, (_, b_row) in enumerate(breaches.iterrows(), start=14):
            ws_summary.cell(row=row_idx, column=1, value=b_row["date"])
            ws_summary.cell(row=row_idx, column=2, value=b_row["desk"])
            ws_summary.cell(row=row_idx, column=3, value=b_row["counterparty"])
            exp_c = ws_summary.cell(row=row_idx, column=4, value=float(b_row["exposure_amount"]))
            exp_c.number_format = "#,##0.00"
            lim_c = ws_summary.cell(row=row_idx, column=5, value=float(b_row["limit_amount"]))
            lim_c.number_format = "#,##0.00"
            util_c = ws_summary.cell(row=row_idx, column=6, value=float(b_row["utilization_pct"]) / 100.0)
            util_c.number_format = "0.00%"
            st_c = ws_summary.cell(row=row_idx, column=7, value=b_row["status"])
            fill, font = STATUS_STYLES["Red"]
            st_c.fill = fill
            st_c.font = font

    summary_widths = {1: 22, 2: 24, 3: 24, 4: 16, 5: 16, 6: 14, 7: 12}
    for col_idx, width in summary_widths.items():
        ws_summary.column_dimensions[get_column_letter(col_idx)].width = width

    # 2. Escalation List sheet
    ws_esc = wb.create_sheet(title="Escalation List")
    _style_worksheet_table(
        ws_esc,
        escalation_df[REPORT_COLUMNS],
        currency_cols={"exposure_amount", "limit_amount", "dod_change_amount"},
        pct_cols={"utilization_pct", "dod_change_pct"},
        status_col_name="status",
        wrap_cols={"comment"},
    )

    # 3. Full Report sheet
    ws_full = wb.create_sheet(title="Full Report")
    _style_worksheet_table(
        ws_full,
        report_df[REPORT_COLUMNS],
        currency_cols={"exposure_amount", "limit_amount", "dod_change_amount"},
        pct_cols={"utilization_pct", "dod_change_pct"},
        status_col_name="status",
        wrap_cols={"comment"},
    )

    # 4. Data Quality sheet
    ws_dq = wb.create_sheet(title="Data Quality")
    _style_worksheet_table(
        ws_dq,
        dq_df[DQ_COLUMNS],
        currency_cols=set(),
        pct_cols=set(),
        status_col_name=None,
        wrap_cols={"details"},
    )

    excel_path = output_dir / "risk_report.xlsx"
    wb.save(excel_path)
    return excel_path


def export_reports(
    report_df: pd.DataFrame,
    dq_issues: list[dict[str, str]],
    output_dir: Path,
    report_date: str | None = None,
    run_timestamp: str = "",
) -> dict[str, Path]:
    """Export CSVs (full, escalation, data quality) and formatted Excel workbook."""
    output_dir.mkdir(parents=True, exist_ok=True)

    full_report_df = report_df[REPORT_COLUMNS].copy()
    escalation_df = build_escalation_df(report_df)[REPORT_COLUMNS].copy()
    dq_df = pd.DataFrame(dq_issues, columns=DQ_COLUMNS)

    full_path = output_dir / "full_report.csv"
    escalation_path = output_dir / "escalation_list.csv"
    dq_path = output_dir / "data_quality_report.csv"

    full_report_df.to_csv(full_path, index=False)
    escalation_df.to_csv(escalation_path, index=False)
    dq_df.to_csv(dq_path, index=False)

    excel_path = export_excel_report(
        report_df=full_report_df,
        escalation_df=escalation_df,
        dq_df=dq_df,
        output_dir=output_dir,
        report_date=report_date,
        run_timestamp=run_timestamp,
    )

    return {
        "full_report": full_path,
        "escalation_list": escalation_path,
        "data_quality": dq_path,
        "excel_report": excel_path,
    }


def export_run_summary(
    output_dir: Path,
    run_timestamp: str,
    report_date: str | None,
    config_path: Path,
    exposures_path: Path,
    limits_path: Path,
    raw_counts: dict[str, int],
    valid_counts: dict[str, int],
    reported_rows: int,
    excluded_records: list[dict[str, str]],
    report_df: pd.DataFrame,
    dq_issues_count: int,
) -> Path:
    """Write output/run_summary.json as an audit trail for the monitoring run."""
    counts = report_df["status"].value_counts() if not report_df.empty else pd.Series(dtype=int)
    summary_payload = {
        "run_timestamp_utc": run_timestamp,
        "report_date": report_date or "ALL",
        "config_file": _display_path(config_path),
        "input_files": {
            "exposures": _display_path(exposures_path),
            "limits": _display_path(limits_path),
        },
        "row_counts": {
            "exposures_raw": raw_counts["exposures"],
            "limits_raw": raw_counts["limits"],
            "exposures_valid": valid_counts["exposures"],
            "limits_valid": valid_counts["limits"],
            "exposures_excluded": sum(1 for r in excluded_records if r["source"] == "exposures"),
            "limits_excluded": sum(1 for r in excluded_records if r["source"] == "limits"),
            "reported_rows": reported_rows,
        },
        "excluded_rows": excluded_records,
        "status_counts": {
            "Green": int(counts.get("Green", 0)),
            "Amber": int(counts.get("Amber", 0)),
            "Red": int(counts.get("Red", 0)),
        },
        "data_quality_issues_count": dq_issues_count,
    }

    summary_path = output_dir / "run_summary.json"
    with summary_path.open("w", encoding="utf-8") as fh:
        json.dump(summary_payload, fh, indent=2)
    return summary_path


def log_summary(report_df: pd.DataFrame, logger: logging.Logger) -> None:
    """Log status counts, top 3 worst breaches, and top 5 biggest movers."""
    total_rows = len(report_df)
    counts = report_df["status"].value_counts() if not report_df.empty else pd.Series(dtype=int)
    green_count = int(counts.get("Green", 0))
    amber_count = int(counts.get("Amber", 0))
    red_count = int(counts.get("Red", 0))

    logger.info("--- Monitoring Summary ---")
    logger.info("Total rows reported : %d", total_rows)
    logger.info("Green               : %d", green_count)
    logger.info("Amber               : %d", amber_count)
    logger.info("Red                 : %d", red_count)

    logger.info("--- Top 3 Worst Breaches ---")
    breaches = (
        report_df[report_df["status"] == "Red"]
        .sort_values(by="utilization_pct", ascending=False)
        .head(3)
    )
    if breaches.empty:
        logger.info("No Red limit breaches detected.")
    else:
        for idx, (_, row) in enumerate(breaches.iterrows(), start=1):
            logger.info(
                "%d. %s | %s | %s | %.2f%% (%s vs %s)",
                idx,
                row["date"],
                row["desk"],
                row["counterparty"],
                float(row["utilization_pct"]),
                _format_millions(float(row["exposure_amount"])),
                _format_millions(float(row["limit_amount"])),
            )

    logger.info("--- Top 5 Biggest Movers (Day-over-Day) ---")
    movers = report_df[report_df["dod_change_pct"].notna()].copy()
    if movers.empty:
        logger.info("No day-over-day movement records available.")
    else:
        movers["_abs_pct"] = movers["dod_change_pct"].astype(float).abs()
        top_movers = movers.sort_values(by="_abs_pct", ascending=False).head(5)
        for idx, (_, row) in enumerate(top_movers.iterrows(), start=1):
            logger.info(
                "%d. %s | %s | %s | %+.2f%% (%+.2f) | %s",
                idx,
                row["date"],
                row["desk"],
                row["counterparty"],
                float(row["dod_change_pct"]),
                float(row["dod_change_amount"]),
                row["trend"],
            )


def main(argv: list[str] | None = None) -> None:
    """Run the full daily limit monitoring pipeline."""
    args = parse_args(argv)
    config_path = _resolve_path(args.config)
    config = load_config(config_path)

    paths_cfg = config.get("paths", {})
    exposures_path = _resolve_path(paths_cfg.get("exposures_file", "data/exposures.csv"))
    limits_path = _resolve_path(paths_cfg.get("limits_file", "data/limits.csv"))
    output_dir = _resolve_path(args.output_dir or paths_cfg.get("output_dir", "output"))
    report_date: str | None = args.date if args.date is not None else config.get("report_date")

    logger = setup_logging(output_dir)
    run_timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    logger.info("Starting Limit & Threshold Monitor (config=%s, date=%s)", _display_path(config_path), report_date or "ALL")

    exposures_df, limits_df = load_data(exposures_path, limits_path)
    raw_counts = {"exposures": len(exposures_df), "limits": len(limits_df)}

    # Keep history up to report_date so DoD movement and streaks have historical context
    if report_date:
        exposures_df = exposures_df[exposures_df["date"].astype(str) <= report_date].copy()

    clean_exposures, clean_limits, dq_issues, excluded_records = validate_data(
        exposures_df, limits_df, logger=logger
    )
    valid_counts = {"exposures": len(clean_exposures), "limits": len(clean_limits)}

    merged_df = clean_exposures.merge(
        clean_limits,
        on=["desk", "counterparty"],
        how="inner",
    )

    move_cfg = config.get("movement_settings", {})
    stable_band_pct = float(move_cfg.get("stable_band_pct", STABLE_BAND_PCT))
    unusual_jump_pct = float(move_cfg.get("unusual_jump_pct", UNUSUAL_JUMP_PCT))

    scored_df = calculate_utilization(merged_df)
    moved_df, movement_issues = analyze_movements(
        scored_df,
        stable_band_pct=stable_band_pct,
        unusual_jump_pct=unusual_jump_pct,
        logger=logger,
    )
    dq_issues.extend(movement_issues)

    status_df = assign_status(moved_df, config=config)
    commented_df = generate_comment(status_df, config=config)

    if report_date:
        report_df = commented_df[commented_df["date"].astype(str) == report_date].reset_index(drop=True)
        if report_df.empty:
            logger.warning("No valid exposure records found for requested --date %s.", report_date)
    else:
        report_df = commented_df

    exported = export_reports(
        report_df=report_df,
        dq_issues=dq_issues,
        output_dir=output_dir,
        report_date=report_date,
        run_timestamp=run_timestamp,
    )
    summary_path = export_run_summary(
        output_dir=output_dir,
        run_timestamp=run_timestamp,
        report_date=report_date,
        config_path=config_path,
        exposures_path=exposures_path,
        limits_path=limits_path,
        raw_counts=raw_counts,
        valid_counts=valid_counts,
        reported_rows=len(report_df),
        excluded_records=excluded_records,
        report_df=report_df,
        dq_issues_count=len(dq_issues),
    )

    log_summary(report_df, logger)
    logger.info("Exported full report         -> %s", _display_path(exported["full_report"]))
    logger.info("Exported escalation list     -> %s", _display_path(exported["escalation_list"]))
    logger.info("Exported data quality report -> %s", _display_path(exported["data_quality"]))
    logger.info("Exported Excel workbook      -> %s", _display_path(exported["excel_report"]))
    logger.info("Exported audit summary       -> %s", _display_path(summary_path))


if __name__ == "__main__":
    main()
