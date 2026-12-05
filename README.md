# Limit & Threshold Monitor

[![Tests](https://github.com/aryank52005-coder/limit-threshold-monitor/actions/workflows/tests.yml/badge.svg)](https://github.com/aryank52005-coder/limit-threshold-monitor/actions/workflows/tests.yml)

A Python risk-reporting pipeline that monitors daily counterparty exposures against approved limits, runs data quality controls, tracks day-over-day movement, and exports audit-ready CSV, JSON, and Excel escalation reports.

> **Note:** All datasets (`data/limits.csv`, `data/exposures.csv`) and sample outputs are **100% synthetic** and created for demonstration and interview portfolio purposes only.

For a beginner-friendly, function-by-function walkthrough and interview Q&A, see **[docs/EXPLAINED.md](docs/EXPLAINED.md)**.

---

## Business Context

In banking Market and Credit Risk teams, trading desks must stay within approved counterparty exposure limits. Each day, risk analysts validate upstream exposure feeds, measure utilization (`exposure / limit`), flag early warnings (**Amber**) and limit breaches (**Red**), track persistent multi-day breaches, and escalate exceptions to desk heads with a complete audit trail.

---

## Features

- **Config-Driven RAG Thresholds:** Default thresholds (`< 80%` Green, `80%–100%` Amber, `> 100%` Red) plus per-desk overrides (e.g., `FX` Amber at `85%`) in `config.json`.
- **7 Data Quality Control Checks:** Catches and logs missing values, negative exposures, non-positive limits, duplicates, unmapped counterparties, missing date gaps, and `>50%` day-over-day jumps to `output/data_quality_report.csv`.
- **Day-over-Day Movement Analysis:** Computes dollar change, percentage change, and a `worsening / improving / stable` trend flag (`±2%` stable band).
- **Escalation Comments & Streaks:** Auto-generates plain-English escalation notes and counts consecutive days in warning or breach.
- **Formatted Excel & Audit Exports:** Produces `output/risk_report.xlsx` (4 styled tabs with RAG fills), CSV reports, `output/run_log.txt`, and `output/run_summary.json`.
- **CLI, Dashboard & CI Ready:** Supports `--date`, `--config`, and `--output-dir` flags, includes an interactive Streamlit dashboard (`dashboard.py`), and runs `pytest` via GitHub Actions.

---

## Project Structure

```text
limit-threshold-monitor/
├── .github/workflows/tests.yml     # GitHub Actions CI (runs pytest on push)
├── data/
│   ├── exposures.csv               # Synthetic 5-day exposures (+ 2 deliberate issues)
│   └── limits.csv                  # Synthetic limits for 10 counterparties across 4 desks
├── docs/
│   ├── EXPLAINED.md                # Beginner guide, worked example, 12 interview Q&As
│   └── sample_output/              # Checked-in sample outputs for quick preview
│       ├── data_quality_report.csv
│       ├── escalation_list.csv
│       └── risk_report.xlsx
├── src/
│   ├── generate_sample_data.py     # Reproducible synthetic data generator (seed = 42)
│   └── monitor.py                  # Core validation, scoring, movement, and export pipeline
├── tests/
│   └── test_monitor.py             # 11 pytest unit and integration tests
├── .gitignore
├── config.json                     # Thresholds, desk overrides, movement rules, paths
├── dashboard.py                    # Interactive Streamlit dashboard UI
├── README.md
└── requirements.txt                # pandas, openpyxl, pytest, streamlit
```

*(Running the script creates an `output/` directory locally, which is gitignored.)*

---

## Quick Start

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python src/monitor.py
```

### Launch the Interactive Dashboard

```bash
streamlit run dashboard.py
```

Opens at `http://localhost:8501` with sidebar filters (Business Date, Desk, RAG Status), KPI cards, utilization charts, color-coded Escalation & Full Report tables, Data Quality & Audit tabs, a one-click **Re-run Monitor Pipeline** button, and an Excel download button. *(You can also deploy `dashboard.py` for free on [Streamlit Community Cloud](https://share.streamlit.io).)*

*(Optional)* Regenerate synthetic inputs first with `python src/generate_sample_data.py`.

---

## CLI Options

| Flag | Default | Description |
| :--- | :--- | :--- |
| `--date` | `None` (all dates) | Report a single business date (`YYYY-MM-DD`) while keeping prior history for DoD movement and streaks. |
| `--config` | `config.json` | Path to a custom JSON configuration file. |
| `--output-dir` | `output` (from config) | Directory where CSV, Excel, log, and JSON audit files are written. |

Example single-date run:

```bash
python src/monitor.py --date 2026-12-03 --output-dir output
```

---

## How to Run Tests

```bash
pytest -v
```

---

## Sample Output

Full sample artifacts are checked into `docs/sample_output/` ([escalation_list.csv](docs/sample_output/escalation_list.csv), [data_quality_report.csv](docs/sample_output/data_quality_report.csv), [risk_report.xlsx](docs/sample_output/risk_report.xlsx)).

**Console summary (synthetic 5-day run):**

```text
Total rows reported : 49  (2 invalid exposure rows excluded & logged)
Green: 36 | Amber: 7 | Red: 6

Top 3 Worst Breaches:
1. 2026-12-03 | Credit | Apex Hedge Fund    | 118.93% (5.9M vs 5.0M)
2. 2026-12-02 | Credit | Apex Hedge Fund    | 112.27% (5.6M vs 5.0M)
3. 2026-12-04 | Credit | Crestline Partners | 109.31% (8.2M vs 7.5M)
```

**Top breach row in `docs/sample_output/escalation_list.csv`:**

> `2026-12-03 | Credit | Apex Hedge Fund | 118.93% | worsening | Red` — *"Apex Hedge Fund (Credit desk) breached limit by 18.9% on 2026-12-03. Exposure 5.9M vs limit 5.0M. Escalate to desk head. (3rd consecutive day in breach)"*

---

## Design Decisions

- **Quarantine, don't delete:** Bad rows are excluded from utilization math and recorded in `data_quality_report.csv` and `run_summary.json` rather than silently dropped or modifying raw files.
- **Config over hardcoded rules:** Thresholds and desk overrides (`FX` Amber at `85%`) live in `config.json`.
- **Explicit boundary rules:** `< 80%` = Green, `80%–100%` inclusive = Amber (full limit = urgent warning), `> 100%` = Red (breach).

---

## Limitations & Future Improvements

- **Limitations:** Uses flat synthetic CSVs in a single currency (USD), checks consecutive valid rows rather than a market holiday calendar, and runs as a daily batch job.
- **Future Improvements:** Load feeds from a SQL risk warehouse, add FX currency conversion and trading-calendar awareness, send automated email/Slack breach alerts, and connect a Power BI dashboard.
