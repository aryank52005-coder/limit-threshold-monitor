"""Unit and integration tests for src/monitor.py."""

import json
from pathlib import Path
import sys

from openpyxl import load_workbook
import pandas as pd

# Allow importing monitor.py directly when running `pytest` from project root
SRC_DIR = Path(__file__).resolve().parent.parent / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

import monitor  # noqa: E402


def test_calculate_utilization():
    """Utilization should equal (exposure_amount / limit_amount) * 100 rounded to 2 decimals."""
    df = pd.DataFrame(
        [
            {"exposure_amount": 4_000_000.0, "limit_amount": 5_000_000.0},
            {"exposure_amount": 5_613_389.85, "limit_amount": 5_000_000.0},
        ]
    )
    result = monitor.calculate_utilization(df)
    assert list(result["utilization_pct"]) == [80.0, 112.27]


def test_exposure_below_80_pct_is_green():
    """Utilization strictly under the 80% Amber threshold should be Green."""
    df = pd.DataFrame([{"desk": "Credit", "utilization_pct": 79.99}])
    result = monitor.assign_status(df)
    assert result.loc[0, "status"] == "Green"


def test_exposure_exactly_at_80_pct_is_amber():
    """Boundary rule: exactly 80.0% utilization enters the Amber warning zone."""
    df = pd.DataFrame([{"desk": "Credit", "utilization_pct": 80.0}])
    result = monitor.assign_status(df)
    assert result.loc[0, "status"] == "Amber"


def test_exposure_exactly_at_limit_is_amber_not_red():
    """Boundary rule: exactly 100.0% is Amber (a Red breach requires > 100%)."""
    df = pd.DataFrame([{"desk": "Credit", "utilization_pct": 100.0}])
    result = monitor.assign_status(df)
    assert result.loc[0, "status"] == "Amber"


def test_exposure_above_limit_is_red():
    """Utilization strictly over 100.0% should be classified as Red."""
    df = pd.DataFrame([{"desk": "Credit", "utilization_pct": 100.01}])
    result = monitor.assign_status(df)
    assert result.loc[0, "status"] == "Red"


def test_desk_threshold_override_applies_custom_amber():
    """FX override (amber=85%) should treat 83% as Green while Credit treats 83% as Amber."""
    config = {
        "default_thresholds": {"amber": 80.0, "red": 100.0},
        "desk_thresholds": {"FX": {"amber": 85.0, "red": 100.0}},
    }
    df = pd.DataFrame(
        [
            {"desk": "FX", "utilization_pct": 83.0},
            {"desk": "Credit", "utilization_pct": 83.0},
        ]
    )
    result = monitor.assign_status(df, config=config)
    assert list(result["status"]) == ["Green", "Amber"]


def test_validate_data_excludes_missing_values_and_unmapped_counterparties():
    """Missing values and unmapped counterparties should be excluded and logged as issues."""
    limits_df = pd.DataFrame(
        [{"desk": "Rates", "counterparty": "Alpha Bank", "limit_amount": 10_000_000.0}]
    )
    exposures_df = pd.DataFrame(
        [
            {"date": "2026-12-01", "desk": "Rates", "counterparty": "Alpha Bank", "exposure_amount": 5_000_000.0},
            {"date": "2026-12-02", "desk": "Rates", "counterparty": "Alpha Bank", "exposure_amount": None},
            {"date": "2026-12-01", "desk": "FX", "counterparty": "Ghost LLC", "exposure_amount": 2_000_000.0},
        ]
    )

    clean_exp, clean_lim, dq_issues, excluded = monitor.validate_data(exposures_df, limits_df)

    assert len(clean_lim) == 1
    assert len(clean_exp) == 1
    assert clean_exp.loc[0, "counterparty"] == "Alpha Bank"

    check_names = {issue["check_name"] for issue in dq_issues}
    assert "missing_value" in check_names
    assert "unmapped_counterparty" in check_names
    assert "missing_date_gap" in check_names
    assert len(excluded) == 2


def test_validate_data_catches_negative_non_positive_duplicates_and_gaps():
    """Control checks should catch negative exposures, <=0 limits, duplicates, and date gaps."""
    limits_df = pd.DataFrame(
        [
            {"desk": "Credit", "counterparty": "Good Fund", "limit_amount": 5_000_000.0},
            {"desk": "Credit", "counterparty": "Zero Limit Fund", "limit_amount": 0.0},
        ]
    )
    exposures_df = pd.DataFrame(
        [
            {"date": "2026-12-01", "desk": "Credit", "counterparty": "Good Fund", "exposure_amount": 2_000_000.0},
            {"date": "2026-12-01", "desk": "Credit", "counterparty": "Good Fund", "exposure_amount": 2_500_000.0},
            {"date": "2026-12-02", "desk": "Credit", "counterparty": "Good Fund", "exposure_amount": -100_000.0},
        ]
    )

    clean_exp, clean_lim, dq_issues, _ = monitor.validate_data(exposures_df, limits_df)

    assert len(clean_lim) == 1
    assert len(clean_exp) == 1
    assert clean_exp.loc[0, "exposure_amount"] == 2_000_000.0

    check_names = {issue["check_name"] for issue in dq_issues}
    assert {"non_positive_limit", "duplicate_record", "negative_exposure", "missing_date_gap"}.issubset(
        check_names
    )


def test_movement_analysis_calculates_dod_trends_and_flags_unusual_jump():
    """DoD changes, trend flags, and >50% unusual movement warnings should be calculated accurately."""
    df = pd.DataFrame(
        [
            {"date": "2026-12-01", "desk": "Equities", "counterparty": "Summit Quant", "exposure_amount": 2_000_000.0},
            {"date": "2026-12-02", "desk": "Equities", "counterparty": "Summit Quant", "exposure_amount": 2_020_000.0},
            {"date": "2026-12-03", "desk": "Equities", "counterparty": "Summit Quant", "exposure_amount": 3_500_000.0},
            {"date": "2026-12-04", "desk": "Equities", "counterparty": "Summit Quant", "exposure_amount": 3_000_000.0},
        ]
    )

    moved_df, issues = monitor.analyze_movements(df, stable_band_pct=2.0, unusual_jump_pct=50.0)

    assert list(moved_df["trend"]) == ["N/A", "stable", "worsening", "improving"]
    assert round(float(moved_df.loc[2, "dod_change_pct"]), 2) == 73.27
    assert len(issues) == 1
    assert issues[0]["check_name"] == "unusual_movement"
    assert issues[0]["date"] == "2026-12-03"


def test_consecutive_day_breach_counting_and_comment_generation():
    """Consecutive Red/Amber streaks should increment properly and reset after a Green day."""
    df = pd.DataFrame(
        [
            {
                "date": "2026-11-30",
                "desk": "Credit",
                "counterparty": "Apex Fund",
                "exposure_amount": 4_500_000.0,
                "limit_amount": 5_000_000.0,
                "utilization_pct": 90.0,
                "status": "Amber",
            },
            {
                "date": "2026-12-01",
                "desk": "Credit",
                "counterparty": "Apex Fund",
                "exposure_amount": 5_500_000.0,
                "limit_amount": 5_000_000.0,
                "utilization_pct": 110.0,
                "status": "Red",
            },
            {
                "date": "2026-12-02",
                "desk": "Credit",
                "counterparty": "Apex Fund",
                "exposure_amount": 5_800_000.0,
                "limit_amount": 5_000_000.0,
                "utilization_pct": 116.0,
                "status": "Red",
            },
            {
                "date": "2026-12-03",
                "desk": "Credit",
                "counterparty": "Apex Fund",
                "exposure_amount": 3_000_000.0,
                "limit_amount": 5_000_000.0,
                "utilization_pct": 60.0,
                "status": "Green",
            },
            {
                "date": "2026-12-04",
                "desk": "Credit",
                "counterparty": "Apex Fund",
                "exposure_amount": 5_200_000.0,
                "limit_amount": 5_000_000.0,
                "utilization_pct": 104.0,
                "status": "Red",
            },
        ]
    )

    result = monitor.generate_comment(df)
    comments = result["comment"].tolist()

    assert "Monitor closely." in comments[0]
    assert "consecutive" not in comments[0]
    assert "breached limit by 10.0%" in comments[1]
    assert "2nd consecutive day in Amber/Red" in comments[1]
    assert "2nd consecutive day in breach" in comments[2]
    assert comments[3] == ""
    # Streak reset after Green day
    assert "breached limit by 4.0%" in comments[4]
    assert "consecutive" not in comments[4]


def test_cli_end_to_end_with_date_and_output_dir(tmp_path: Path):
    """End-to-end CLI run with --date and --output-dir should create all CSV, JSON, log, and Excel artifacts."""
    limits_csv = tmp_path / "limits.csv"
    exposures_csv = tmp_path / "exposures.csv"
    config_json = tmp_path / "config.json"
    out_dir = tmp_path / "out"

    pd.DataFrame(
        [{"desk": "Credit", "counterparty": "Test Corp", "limit_amount": 1_000_000.0}]
    ).to_csv(limits_csv, index=False)

    pd.DataFrame(
        [
            {"date": "2026-12-01", "desk": "Credit", "counterparty": "Test Corp", "exposure_amount": 1_100_000.0},
            {"date": "2026-12-02", "desk": "Credit", "counterparty": "Test Corp", "exposure_amount": 1_200_000.0},
        ]
    ).to_csv(exposures_csv, index=False)

    config_json.write_text(
        json.dumps(
            {
                "default_thresholds": {"amber": 80.0, "red": 100.0},
                "desk_thresholds": {},
                "movement_settings": {"stable_band_pct": 2.0, "unusual_jump_pct": 50.0},
                "paths": {
                    "exposures_file": str(exposures_csv),
                    "limits_file": str(limits_csv),
                    "output_dir": str(out_dir),
                },
                "report_date": None,
            }
        ),
        encoding="utf-8",
    )

    monitor.main(["--config", str(config_json), "--date", "2026-12-02", "--output-dir", str(out_dir)])

    assert (out_dir / "full_report.csv").exists()
    assert (out_dir / "escalation_list.csv").exists()
    assert (out_dir / "data_quality_report.csv").exists()
    assert (out_dir / "run_log.txt").exists()
    assert (out_dir / "run_summary.json").exists()
    assert (out_dir / "risk_report.xlsx").exists()

    full_df = pd.read_csv(out_dir / "full_report.csv")
    assert len(full_df) == 1
    assert full_df.loc[0, "date"] == "2026-12-02"
    assert "2nd consecutive day in breach" in full_df.loc[0, "comment"]

    wb = load_workbook(out_dir / "risk_report.xlsx")
    assert wb.sheetnames == ["Summary", "Escalation List", "Full Report", "Data Quality"]

    summary = json.loads((out_dir / "run_summary.json").read_text(encoding="utf-8"))
    assert summary["report_date"] == "2026-12-02"
    assert summary["status_counts"]["Red"] == 1


def test_streamlit_dashboard_renders_without_error():
    """Streamlit dashboard should render KPI metrics cleanly without runtime exceptions."""
    from streamlit.testing.v1 import AppTest

    dashboard_path = Path(__file__).resolve().parent.parent / "dashboard.py"
    app = AppTest.from_file(str(dashboard_path)).run(timeout=20)

    assert not app.exception
    metric_labels = [m.label for m in app.metric]
    assert "Rows in View" in metric_labels
    assert "🔴 Red Breaches" in metric_labels

