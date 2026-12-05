"""Generate realistic sample limit and exposure CSV files for the monitor.

Run from the project root:
    python src/generate_sample_data.py
"""

from pathlib import Path
import random
import pandas as pd

# Fixed seed so every run produces the exact same sample dataset
RANDOM_SEED = 42

# Resolve paths relative to the project root (one level up from src/)
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"


def build_limits_data() -> pd.DataFrame:
    """Create a realistic table of counterparty credit/market limits across desks."""
    # Amounts are in USD (e.g., 5,000,000 = $5.0M)
    limits = [
        {"desk": "Rates", "counterparty": "Atlas Capital", "limit_amount": 10_000_000},
        {"desk": "Rates", "counterparty": "Meridian Bank", "limit_amount": 8_000_000},
        {"desk": "Rates", "counterparty": "Nordic Pension", "limit_amount": 6_000_000},
        {"desk": "Credit", "counterparty": "Apex Hedge Fund", "limit_amount": 5_000_000},
        {"desk": "Credit", "counterparty": "Beacon Asset Mgmt", "limit_amount": 4_000_000},
        {"desk": "Credit", "counterparty": "Crestline Partners", "limit_amount": 7_500_000},
        {"desk": "FX", "counterparty": "Horizon Global", "limit_amount": 12_000_000},
        {"desk": "FX", "counterparty": "Pacific Sovereign", "limit_amount": 9_000_000},
        {"desk": "Equities", "counterparty": "Summit Quant", "limit_amount": 6_500_000},
        {"desk": "Equities", "counterparty": "Vanguardia Corp", "limit_amount": 5_500_000},
    ]
    return pd.DataFrame(limits)


def build_exposures_data(limits_df: pd.DataFrame) -> pd.DataFrame:
    """Generate 5 business days of daily exposures with a mix of Green, Amber, Red,
    plus two deliberate data quality issues for validation testing.
    """
    random.seed(RANDOM_SEED)

    # 5 consecutive business days (Mon - Fri)
    business_days = [
        "2026-11-30",
        "2026-12-01",
        "2026-12-02",
        "2026-12-03",
        "2026-12-04",
    ]

    # Utilization profiles per counterparty so we get:
    # - mostly Green (< 80%)
    # - some Amber (80% - 100%)
    # - a few Red (> 100%), including multi-day consecutive streaks
    profiles = {
        ("Rates", "Atlas Capital"): [0.55, 0.62, 0.58, 0.65, 0.70],
        ("Rates", "Meridian Bank"): [0.72, 0.84, 0.89, 0.76, 0.68],        # 2-day Amber
        ("Rates", "Nordic Pension"): [0.40, 0.45, 0.42, 0.48, 0.51],
        ("Credit", "Apex Hedge Fund"): [0.92, 1.06, 1.12, 1.18, 0.95],     # 5-day Amber/Red streak (3 Red days)
        ("Credit", "Beacon Asset Mgmt"): [0.60, 0.64, 0.63, 0.59, 0.66],
        ("Credit", "Crestline Partners"): [0.78, 0.85, 0.91, 1.04, 1.09],  # 4-day Amber->Red escalation
        ("FX", "Horizon Global"): [0.50, 0.52, 0.49, 0.55, 0.53],
        ("FX", "Pacific Sovereign"): [0.65, 0.71, 0.83, 0.87, 0.74],       # 2-day Amber
        ("Equities", "Summit Quant"): [0.48, 0.54, 0.61, 0.58, 1.03],      # Single-day Red spike on Friday
        ("Equities", "Vanguardia Corp"): [0.35, 0.42, 0.39, 0.44, 0.41],
    }

    rows = []
    for _, limit_row in limits_df.iterrows():
        desk = limit_row["desk"]
        counterparty = limit_row["counterparty"]
        limit_amount = limit_row["limit_amount"]
        target_ratios = profiles[(desk, counterparty)]

        for day, ratio in zip(business_days, target_ratios):
            # Add tiny +/-1.5% realistic daily noise while keeping intended status bands
            jitter = random.uniform(-0.015, 0.015)
            exposure = round(limit_amount * (ratio + jitter), 2)
            rows.append(
                {
                    "date": day,
                    "desk": desk,
                    "counterparty": counterparty,
                    "exposure_amount": exposure,
                }
            )

    exposures_df = pd.DataFrame(rows)

    # Deliberate Data Issue 1: Missing exposure value on one row
    exposures_df.loc[
        (exposures_df["date"] == "2026-12-02")
        & (exposures_df["counterparty"] == "Nordic Pension"),
        "exposure_amount",
    ] = None

    # Deliberate Data Issue 2: A counterparty in exposures with no matching limit
    orphan_row = pd.DataFrame(
        [
            {
                "date": "2026-12-03",
                "desk": "FX",
                "counterparty": "Unmapped Trading LLC",
                "exposure_amount": 3_250_000.00,
            }
        ]
    )
    exposures_df = pd.concat([exposures_df, orphan_row], ignore_index=True)

    # Sort chronologically by date, then desk and counterparty
    exposures_df = exposures_df.sort_values(
        by=["date", "desk", "counterparty"]
    ).reset_index(drop=True)

    return exposures_df


def main() -> None:
    """Generate limits.csv and exposures.csv in the data/ directory."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    limits_df = build_limits_data()
    exposures_df = build_exposures_data(limits_df)

    limits_path = DATA_DIR / "limits.csv"
    exposures_path = DATA_DIR / "exposures.csv"

    limits_df.to_csv(limits_path, index=False)
    exposures_df.to_csv(exposures_path, index=False)

    print(f"Saved {len(limits_df)} limits to {limits_path}")
    print(f"Saved {len(exposures_df)} exposure rows to {exposures_path}")


if __name__ == "__main__":
    main()
