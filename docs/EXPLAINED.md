# Limit & Threshold Monitor — Plain-English Guide

This guide explains the entire project in plain English so anyone (including non-programmers and interviewers) can follow what happens from raw CSV files to the final Excel report.

---

## 1. The Problem in 3 Sentences

A **risk limit** is the maximum financial exposure a bank allows a trading desk to hold against a counterparty so one bad trade or default cannot cause catastrophic loss. A **limit breach** happens when actual daily exposure goes above that approved limit (over 100% utilization). Banks monitor exposures against limits every day so risk managers can spot growing exposures early, investigate persistent breaches, and require desk heads to reduce risk before losses happen.

---

## 2. How the Pipeline Works (Step by Step)

```text
load -> validate -> calculate utilization -> classify Green/Amber/Red -> add movement analysis -> write comments -> export
```

*(In code, day-over-day movement runs right after utilization calculation so both utilization and movement metrics sit on every row before comments and export.)*

1. **Load:** Read `config.json` (and any `--date`, `--config`, or `--output-dir` flags), then load `data/exposures.csv` and `data/limits.csv` into `pandas` DataFrames.
2. **Validate:** Check for bad or incomplete records (missing values, negative exposures, zero/negative limits, duplicate rows, unmapped counterparties, and date gaps), exclude unusable rows safely, and log every issue.
3. **Calculate utilization:** Merge valid exposures with their matching `(desk, counterparty)` limits and calculate `utilization_pct = (exposure_amount / limit_amount) * 100`.
4. **Add movement analysis:** Compare each valid exposure to the counterparty's previous valid day to calculate dollar change, percentage change, a trend label (`worsening`, `improving`, or `stable`), and `>50%` jump warnings.
5. **Classify Green / Amber / Red:** Compare each row's utilization against the desk's configured thresholds (`< 80%` Green, `80%–100%` Amber, `> 100%` Red, or `85%` Amber for the FX desk).
6. **Write comments:** Generate plain-English action comments for every Amber and Red row and count how many consecutive days the counterparty has stayed in warning or breach.
7. **Export:** Save the CSV reports (`full_report.csv`, `escalation_list.csv`, `data_quality_report.csv`), the formatted 4-sheet Excel workbook (`risk_report.xlsx`), `run_log.txt`, and `run_summary.json`.

---

## 3. Worked Example with Real Output Numbers

Let's trace **Apex Hedge Fund** on the **Credit** desk (`limit_amount = $5,000,000`):

1. **2026-11-30:** Exposure = `$4,606,741.22` → `92.13%` → **Amber** (`1st` day in Amber/Red).
2. **2026-12-01:** Exposure rises to `$5,258,066.09` → `105.16%` → **Red** (`2nd` consecutive day in Amber/Red, `1st` day in breach).
3. **2026-12-02:** Exposure rises to `$5,613,389.85` → `112.27%` → **Red** (`2nd consecutive day in breach`).
4. **2026-12-03:** Exposure rises to `$5,946,414.57`:
   - **Utilization:** `5,946,414.57 / 5,000,000.00 × 100 = 118.93%`
   - **Status:** `118.93% > 100.0%` → **Red** (breached by `18.9%`)
   - **Day-over-day movement:** `+$333,024.72` (`+5.93%` vs `2026-12-02`) → `worsening` (exceeds the `+2%` stable band)
   - **Breach streak:** `3rd consecutive day in breach` (`2026-12-01`, `2026-12-02`, `2026-12-03`)
   - **Auto-generated comment in `escalation_list.csv`:**
     > `Apex Hedge Fund (Credit desk) breached limit by 18.9% on 2026-12-03. Exposure 5.9M vs limit 5.0M. Escalate to desk head. (3rd consecutive day in breach)`
5. **2026-12-04:** Exposure drops to `$4,675,974.81` (`93.52%`, `-21.36%` DoD → `improving`), moving back from **Red** to **Amber** (`5th consecutive day in Amber/Red`).

---

## 4. Function-by-Function Guide (`src/monitor.py`)

| Function | What It Does (One Sentence) | Why It Exists |
| :--- | :--- | :--- |
| `parse_args` | Parses optional `--date`, `--config`, and `--output-dir` CLI arguments. | Lets analysts run a single business date or custom paths without editing code. |
| `load_config` | Reads thresholds, desk overrides, movement settings, and file paths from `config.json`. | Keeps business rules separate from Python logic. |
| `setup_logging` | Configures timestamped console and `run_log.txt` logging. | Creates an auditable record of every run, warning, and exclusion. |
| `load_data` | Reads `exposures.csv` and `limits.csv` into `pandas` DataFrames. | Separates file I/O from validation and scoring logic. |
| `validate_data` | Checks for missing values, invalid numbers, duplicates, unmapped counterparties, and date gaps. | Prevents corrupt rows from breaking math or hiding data issues. |
| `calculate_utilization` | Computes `(exposure_amount / limit_amount) * 100` rounded to 2 decimal places. | Measures how much of each counterparty's limit is currently used. |
| `analyze_movements` | Calculates day-over-day dollar/`%` change, trend labels, and `>50%` jump warnings. | Shows risk direction and spots sudden spikes that need review. |
| `get_thresholds_for_desk` | Returns `(amber, red)` thresholds for a given desk using any `desk_thresholds` override. | Supports different risk tolerances per trading desk. |
| `assign_status` | Labels each row `Green`, `Amber`, or `Red` using the desk's thresholds. | Turns raw percentages into clear RAG escalation buckets. |
| `generate_comment` | Writes plain-English comments for Amber/Red rows and tracks consecutive-day streaks. | Saves analysts manual write-up time and highlights repeat breaches. |
| `build_escalation_df` | Filters to `Red` and `Amber` rows and sorts `Red` first by highest utilization. | Puts the most urgent exceptions at the top for desk heads. |
| `export_excel_report` | Builds the formatted 4-sheet `risk_report.xlsx` workbook with `openpyxl`. | Produces an executive-ready Excel pack with RAG fills and number formats. |
| `export_reports` | Saves the 3 CSV reports and triggers the Excel export. | Centralizes all report file generation in one step. |
| `export_run_summary` | Writes `run_summary.json` with row counts, excluded rows, and status totals. | Provides a machine-readable audit summary for governance checks. |
| `log_summary` | Logs total rows, Green/Amber/Red counts, top 3 breaches, and top 5 movers. | Gives an immediate high-level summary in the terminal and log file. |
| `main` | Connects every step from config loading to report export in sequence. | Serves as the single entry point for the pipeline. |

*(Small internal helpers `_resolve_path`, `_display_path`, `_make_dq_record`, `_format_millions`, `_ordinal`, and `_style_worksheet_table` handle path normalization, formatting, and Excel table styling cleanly.)*

---

## 5. Design Decisions in Simple Words

- **Why bad rows are excluded and logged instead of deleted:** Never silently delete data in risk management, and never modify raw upstream files. Excluding bad rows from calculations stops crashes (`NaN`, division by zero), while logging them in `data_quality_report.csv` and `run_summary.json` gives operations an exact list to investigate and fix.
- **Why thresholds live in `config.json`:** Risk limits and warning levels are policy decisions, not code logic. Putting them in `config.json` lets a risk manager update thresholds without asking a developer to edit Python files.
- **Why the FX desk has an `85%` override:** Foreign exchange desks often experience higher routine intraday turnover and tighter hedging turnover than illiquid credit books. Setting `FX` Amber to `85%` (while keeping `Red` at `100%`) demonstrates how one shared monitoring engine can enforce desk-specific risk appetite.
- **How boundaries are handled (`80% = Amber`, `100% = Amber`):** `< 80%` is `Green`, `80%` to `100%` inclusive is `Amber`, and strictly `> 100%` is `Red`. A breach means *exceeding* the limit—sitting at exactly `100.0%` means zero remaining capacity (high alert), whereas `100.01%` is a formal breach.
- **Why unit tests exist:** Risk reporting errors have compliance consequences. Having `pytest` tests—especially on boundary values (`79.99%`, `80.0%`, `100.0%`, `100.01%`) and bad-data edge cases—proves the rules behave identically every time the code changes.

---

## 6. 12 Likely Interview Questions & Model Answers

1. **What does this project do, in simple terms?**
   It simulates a bank's daily risk-limit check: it ingests daily counterparty exposures and approved limits, filters out bad data into a quality report, calculates limit utilization and day-over-day movement, classifies rows as Green/Amber/Red, and outputs an escalation list and formatted Excel pack.

2. **What was the hardest part?**
   Handling `--date` cleanly alongside multi-day logic. If you filter to a single report date at the very beginning, you lose the prior days needed for day-over-day movement and consecutive-day breach counts; loading history up to `--date` first and filtering at export solved that cleanly.

3. **How did you test it?**
   I wrote 11 `pytest` tests in `tests/test_monitor.py` covering utilization math, exact `80%` and `100%` boundary rules, desk threshold overrides, all validation checks, movement jump flags, consecutive-day streak resets after a Green day, and an end-to-end CLI run. They also run automatically in GitHub Actions on every push.

4. **Why did you exclude bad rows instead of filling missing exposures with zero?**
   Filling a missing exposure with `$0` would report `0%` utilization (`Green`) and hide a real exposure that failed to arrive from a trading system. Excluding it and flagging `missing_value` plus `missing_date_gap` alerts risk and operations without fabricating numbers.

5. **What would you do with real bank data?**
   Real feeds would come from SQL tables or risk engines, span multiple currencies (requiring daily FX conversion to a base currency), and include thousands of counterparties across asset classes like derivatives (PFE/EE), bonds, and equities. I would also connect a trading-day holiday calendar so weekends/holidays aren't flagged as missing-date gaps.

6. **How would you scale it if exposures grew from 50 rows to 5 million rows?**
   I would replace the Python `iterrows()` loops in comment generation and Excel styling with vectorized `pandas`/NumPy operations, move input/output storage to SQL or Parquet, and only write summary/exception subsets to Excel (since Excel has a ~1M row limit anyway).

7. **What are the limitations of this project?**
   All sample data is synthetic, amounts are assumed to be in one currency (USD), consecutive-day checks look at adjacent valid rows rather than a market calendar, and it runs as a batch script rather than real-time intraday monitoring.

8. **Why does your trend logic treat `-2%` to `+2%` as `stable`?**
   In live markets, small mark-to-market or FX ticks move exposure by fractions of a percent every day. A `±2%` deadband keeps the `worsening`/`improving` signal focused on meaningful exposure changes rather than noise.

9. **Why did you choose `json` for config instead of `yaml`?**
   Python's standard library includes `json` natively, which avoided adding an external YAML dependency while keeping the project lightweight (`pandas`, `openpyxl`, `pytest` only).

10. **What happens if a counterparty has a `>50%` jump that is still Green (say from 20% to 35%)?**
    It stays `Green` for limit status, but `analyze_movements` still logs an `unusual_movement` warning in `data_quality_report.csv` and `run_log.txt`. A sudden 75% jump could indicate a fat-finger booking error or a large new trade worth checking before it becomes a breach.

11. **How is `escalation_list.csv` sorted, and why?**
    It filters to `Red` and `Amber` only, places all `Red` breaches first, and sorts within each color by highest `utilization_pct` descending. That ensures a desk head sees the worst limit breach at row 1 instead of scanning through dozens of Green rows.

12. **If you had another week to work on this, what would you add next?**
    I would add automated email/Slack alerts routed by desk, store daily snapshots in a SQLite/PostgreSQL database so historical trends persist across runs, and connect a Power BI dashboard on top of the output tables.

---

## 7. 60-Second Pitch & Resume Bullet

### 60-Second Interview Pitch

> "I built a Python risk-monitoring tool called **limit-threshold-monitor** to simulate how a bank's Market or Credit Risk team tracks daily counterparty exposures against approved limits. The script loads daily exposure and limit CSVs, runs automated data-quality checks—catching missing values, negative exposures, duplicates, unmapped counterparties, and unusual 50%+ day-over-day jumps—and quarantines bad rows into a separate data quality report rather than silently dropping them. For valid records, it computes utilization, day-over-day movement trends, and Green/Amber/Red classifications using configurable per-desk thresholds in `config.json`. It also tracks multi-day breach streaks, generates escalation comments, and exports CSV reports, a JSON audit trail, and a formatted 4-sheet Excel pack via `openpyxl`, backed by 11 `pytest` unit tests and GitHub Actions CI."

### 2-Line Resume Bullet

- Built an automated Python (`pandas`, `openpyxl`, `pytest`) counterparty limit-monitoring pipeline implementing configurable per-desk RAG thresholds, day-over-day movement/jump analytics, and consecutive-day breach tracking.
- Implemented 7 data-quality control checks, JSON/log audit trails, formatted multi-tab Excel exception reporting, and GitHub Actions CI across 11 unit and CLI integration tests.
