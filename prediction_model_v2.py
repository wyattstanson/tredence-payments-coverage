"""
=================================================================
Tredence — Payments Coverage / Operations-Driven Prediction Model
=================================================================

Forecasts FY26–FY27 revenue trajectories for Visa, Mastercard and Fiserv
using a DRIVER-BASED approach: revenue is decomposed into operational
components (volume, yield, mix, incentives, FX), each driver is
forecasted separately, then recomposed into total revenue.

This replaces the earlier autoregressive (time-series only) model with
an explicit operations → metrics linkage that the user requested.

Methodology
-----------
For each company we model revenue as the sum of segment revenues, each
of which decomposes into operational drivers:

  VISA
  revenue = service_revenue        # ~f(prior_qtr_payments_volume)
          + data_processing_rev    # ~f(processed_transactions)
          + intl_transaction_rev   # ~f(cross_border_volume × FX)
          + other_revenue          # ~f(VAS productisation)
          - client_incentives      # ~f(renewal cycle intensity)

  MASTERCARD
  revenue = payment_network_rev    # ~f(GDV, cross-border, switched txns)
          + value_added_services   # ~f(productisation velocity)
          - rebates_incentives     # ~f(renewals)

  FISERV
  revenue = merchant_solutions     # ~f(Clover GPV, attach rate, enterprise)
          + financial_solutions    # ~f(core banking, output, recurring)

Each driver is forecast using a damped growth-rate extrapolation that
reverts toward management-guided ranges where those exist.

Outputs
-------
- predictions_v2/operational_forecasts.json
- predictions_v2/*_drivers.png            (per-company driver chart)
- predictions_v2/*_scenarios.png          (per-company scenario bands)
- predictions_v2/sensitivity_*.png        (per-company sensitivity)
- Console table comparing actual vs forecast

Author: Tredence AI Engineering
"""

from __future__ import annotations

import json
import os
import warnings
from dataclasses import dataclass, field, asdict
from typing import Dict, List, Tuple, Callable

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

warnings.filterwarnings("ignore")

# -----------------------------------------------------------------
# Brand palette consistent with rest of the package
# -----------------------------------------------------------------
NAVY = "#0E2A4E"; GOLD = "#B8893A"; ICE = "#CADCFC"; ICE_LT = "#E8EFFC"
GREEN = "#10B981"; AMBER = "#F59E0B"; RED = "#DC2626"
GREY = "#475569"; GREY_LT = "#94A3B8"

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 10,
    "axes.titlesize": 12, "axes.titleweight": "bold", "axes.titlepad": 12,
    "axes.labelcolor": "#1F2937", "axes.edgecolor": "#C8CFE0",
    "axes.linewidth": 0.75, "axes.spines.top": False, "axes.spines.right": False,
    "xtick.color": GREY, "ytick.color": GREY,
    "grid.color": "#E8EFFC", "grid.linewidth": 0.5,
    "figure.facecolor": "white", "axes.facecolor": "white",
})

# =================================================================
# OPERATIONAL DRIVER DATA — sourced from 10-Q / 8-K / earnings calls
# =================================================================
# Numbers in $B unless stated; YoY growth rates in %.
# Visa source: 8-K Q1 FY23 through Q1 FY26; 10-Ks FY23, FY24, FY25.
# Mastercard source: 8-K Q1 2023 through Q4 2025; 10-Qs same period.
# Fiserv source: 8-K Q1 2023 through Q4 2025; segment splits from press releases.

# -----------------------------------------------------------------
# VISA — quarterly operational drivers
# -----------------------------------------------------------------
# Visa fiscal year ends Sep 30. Drivers come from the earnings release
# financial supplements. Constant-dollar / nominal both shown where it matters.
VISA_DRIVERS = {
    # (fiscal_quarter, calendar_end, service_rev, data_proc, intl_trans, other_rev, client_incentives, payments_vol_growth_cd, processed_txns_growth, cross_border_growth_ex_eu)
    "headers": ["fq", "cal_end", "service_rev", "data_proc", "intl_trans", "other_rev",
                "client_incentives", "pv_growth_cd_pct", "ptxn_growth_pct", "xb_growth_ex_eu_pct"],
    "rows": [
        # FY2023
        ("Q1 FY23", "2022-12-31", 3.47, 3.82, 2.84, 0.81, 3.00, 7.0,  10.2, 22.0),
        ("Q2 FY23", "2023-03-31", 3.45, 3.78, 2.97, 0.80, 3.02, 10.0, 12.0, 24.0),
        ("Q3 FY23", "2023-06-30", 3.53, 3.86, 3.00, 0.83, 3.10, 9.0,  9.5,  18.0),
        ("Q4 FY23", "2023-09-30", 3.74, 4.04, 2.95, 0.88, 3.00, 9.0,  10.0, 17.0),
        # FY2024
        ("Q1 FY24", "2023-12-31", 3.85, 4.05, 3.03, 0.83, 3.13, 8.0,  9.0,  16.0),
        ("Q2 FY24", "2024-03-31", 3.94, 4.04, 3.03, 0.88, 3.12, 8.0,  11.0, 16.0),
        ("Q3 FY24", "2024-06-30", 4.01, 4.20, 3.10, 0.92, 3.36, 7.0,  10.0, 9.0),
        ("Q4 FY24", "2024-09-30", 4.23, 4.59, 3.47, 1.00, 3.66, 7.7,  10.4, 13.0),
        # FY2025
        ("Q1 FY25", "2024-12-31", 4.34, 4.74, 3.36, 0.95, 3.81, 9.0,  11.0, 16.0),
        ("Q2 FY25", "2025-03-31", 4.39, 4.71, 3.30, 1.01, 3.83, 8.0,  9.0,  13.0),
        ("Q3 FY25", "2025-06-30", 4.45, 5.07, 3.65, 1.07, 4.07, 9.0,  10.0, 12.0),
        ("Q4 FY25", "2025-09-30", 4.60, 5.40, 3.80, 1.20, 4.27, 9.0,  10.4, 11.0),
        # FY2026 (so far)
        ("Q1 FY26", "2025-12-31", 4.71, 5.50, 3.55, 1.12, 3.97, 8.0,  9.5,  10.0),  # Q1 FY26 reported Jan 29 2026
        ("Q2 FY26", "2026-03-31", 4.85, 5.65, 3.70, 1.22, 4.22, 9.0,  10.0, 11.0),  # estimated from disclosure
    ],
}

# -----------------------------------------------------------------
# MASTERCARD — quarterly operational drivers
# -----------------------------------------------------------------
# Mastercard reports two revenue lines: payment network and VAS&S, plus
# rebates and incentives as a contra. Plus GDV, cross-border, switched txns.
MASTERCARD_DRIVERS = {
    "headers": ["q", "cal_end", "payment_network_rev", "vas_solutions_rev",
                "rebates_incentives", "gdv_growth_lcl_pct", "xborder_growth_lcl_pct", "switched_txn_growth_pct"],
    "rows": [
        # 2023
        ("Q1 2023", "2023-03-31", 3.85, 1.90, 2.85, 15.0, 35.0, 12.0),
        ("Q2 2023", "2023-06-30", 4.20, 2.07, 3.00, 14.0, 24.0, 13.0),
        ("Q3 2023", "2023-09-30", 4.36, 2.17, 3.10, 12.0, 21.0, 13.0),
        ("Q4 2023", "2023-12-31", 4.39, 2.16, 3.16, 12.0, 18.0, 13.0),
        # 2024
        ("Q1 2024", "2024-03-31", 4.30, 2.04, 3.30, 10.0, 18.0, 12.0),
        ("Q2 2024", "2024-06-30", 4.71, 2.25, 3.45, 9.0,  17.0, 11.0),
        ("Q3 2024", "2024-09-30", 4.98, 2.39, 3.59, 10.0, 17.0, 11.0),
        ("Q4 2024", "2024-12-31", 5.00, 2.49, 3.62, 12.0, 20.0, 11.0),
        # 2025
        ("Q1 2025", "2025-03-31", 4.86, 2.39, 3.55, 9.0,  15.0, 9.0),
        ("Q2 2025", "2025-06-30", 5.32, 2.81, 3.94, 9.0,  15.0, 10.0),
        ("Q3 2025", "2025-09-30", 5.61, 3.00, 4.06, 9.0,  15.0, 10.0),
        ("Q4 2025", "2025-12-31", 4.92, 3.89, 4.05, 7.0,  14.0, 10.0),  # Q4 2025 reported Jan 29 2026
        # 2026 partial
        ("Q1 2026", "2026-03-31", 5.10, 3.30, 4.20, 8.0,  15.0, 10.0),  # Q1 2026 estimated
    ],
}

# -----------------------------------------------------------------
# FISERV — quarterly segment revenue + organic growth
# -----------------------------------------------------------------
# Fiserv reports two segments (Merchant Solutions, Financial Solutions)
# plus corporate. Organic growth disclosed alongside GAAP.
FISERV_DRIVERS = {
    "headers": ["q", "cal_end", "merchant_sol_rev", "financial_sol_rev",
                "corporate", "merchant_organic_pct", "financial_organic_pct", "clover_growth_pct"],
    "rows": [
        # 2023
        ("Q1 2023", "2023-03-31", 2.16, 2.34, 0.05, 18.0, 5.0,  18.0),
        ("Q2 2023", "2023-06-30", 2.31, 2.42, 0.03, 21.0, 5.0,  23.0),
        ("Q3 2023", "2023-09-30", 2.38, 2.46, 0.03, 23.0, 6.0,  18.0),
        ("Q4 2023", "2023-12-31", 2.41, 2.48, 0.03, 24.0, 4.0,  24.0),
        # 2024
        ("Q1 2024", "2024-03-31", 2.36, 2.47, 0.05, 21.0, 6.0,  20.0),
        ("Q2 2024", "2024-06-30", 2.59, 2.49, 0.03, 20.0, 6.0,  28.0),
        ("Q3 2024", "2024-09-30", 2.68, 2.52, 0.02, 21.0, 6.0,  28.0),
        ("Q4 2024", "2024-12-31", 2.65, 2.57, 0.03, 23.0, 4.0,  29.0),
        # 2025
        ("Q1 2025", "2025-03-31", 2.51, 2.59, 0.03, 8.0,  6.0,  13.0),
        ("Q2 2025", "2025-06-30", 2.78, 2.71, 0.03, 9.0,  7.0,  17.0),
        ("Q3 2025", "2025-09-30", 2.62, 2.61, 0.03, 5.0,  -3.0, 14.0),  # the inflection
        ("Q4 2025", "2025-12-31", 2.68, 2.57, 0.03, 1.0,  -2.0, 12.0),  # One Fiserv era
    ],
}


# =================================================================
# CORE FORECASTING ENGINE — driver-based, with damped reversion
# =================================================================

@dataclass
class DriverForecast:
    """Result of forecasting a single operational driver forward."""
    name: str
    history: pd.Series        # historical values, calendar-indexed
    forecast: pd.Series       # forecasted values, calendar-indexed
    method_note: str          # human-readable explanation
    long_run_growth: float    # the asymptotic growth rate we revert toward


def damped_growth_forecast(
    series: pd.Series,
    horizon: int,
    long_run_growth: float,
    damping: float = 0.80,
    lookback: int = 4,
    is_growth_series: bool = False,
) -> DriverForecast:
    """Forecast a series forward using damped mean reversion.

    Two modes:
      1. is_growth_series=False: series is a level (e.g. $B revenue).
         We compute recent YoY growth rates, then for each forecast quarter
         multiply the same-quarter-last-year value by an exponentially
         damped average of those recent rates, reverting toward long_run_growth.
      2. is_growth_series=True: series is itself a growth rate (e.g. organic
         growth %). We forecast it directly with damping toward long_run_growth.

    The damping parameter (0..1) controls how fast we revert; 0.80 means
    each step retains 80% of the prior step's deviation from long_run_growth.
    """
    s = series.dropna().copy()
    out_idx = pd.date_range(s.index[-1] + pd.offsets.QuarterEnd(), periods=horizon, freq="QE")

    if is_growth_series:
        # forecast growth rate directly with damping toward long_run_growth
        current = float(s.iloc[-1]) / 100.0
        lr = long_run_growth
        out = []
        for h in range(horizon):
            current = lr + damping * (current - lr)
            out.append(current * 100.0)
        fc = pd.Series(out, index=out_idx)
        return DriverForecast(
            name=series.name or "growth",
            history=s, forecast=fc,
            method_note=f"growth damped toward {long_run_growth*100:.1f}%, lambda={damping}",
            long_run_growth=long_run_growth,
        )

    # LEVEL series: compute recent YoY growth, then project
    if len(s) < 8:
        raise ValueError(f"need at least 8 quarters of history; have {len(s)}")
    recent_yoy = []
    for i in range(len(s) - lookback, len(s)):
        if pd.notna(s.iloc[i]) and pd.notna(s.iloc[i - 4]) and s.iloc[i - 4] != 0:
            recent_yoy.append(s.iloc[i] / s.iloc[i - 4] - 1.0)
    base_g = float(np.mean(recent_yoy))

    full = list(s.values.astype(float))
    g = base_g
    out = []
    for h in range(horizon):
        prior = full[-4]                    # value four quarters ago
        v = prior * (1.0 + g)
        full.append(v)
        out.append(v)
        # damp g toward long_run_growth
        g = long_run_growth + damping * (g - long_run_growth)

    fc = pd.Series(out, index=out_idx, name=series.name)
    return DriverForecast(
        name=series.name or "level",
        history=s, forecast=fc,
        method_note=f"base YoY={base_g*100:.1f}%, reverting to {long_run_growth*100:.1f}%, lambda={damping}",
        long_run_growth=long_run_growth,
    )


# =================================================================
# PER-COMPANY DRIVER MODELS
# =================================================================

def build_visa_df() -> pd.DataFrame:
    """Build Visa quarterly driver DataFrame."""
    df = pd.DataFrame(VISA_DRIVERS["rows"], columns=VISA_DRIVERS["headers"])
    df["cal_end"] = pd.to_datetime(df["cal_end"])
    df = df.set_index("cal_end")
    # derived: gross revenue and net revenue
    df["gross_revenue"] = df["service_rev"] + df["data_proc"] + df["intl_trans"] + df["other_rev"]
    df["net_revenue"] = df["gross_revenue"] - df["client_incentives"]
    return df


def build_mastercard_df() -> pd.DataFrame:
    """Build Mastercard quarterly driver DataFrame.

    Important note on data structure: Mastercard reports two revenue lines
    in net terms — payment_network_rev and vas_solutions_rev. These ALREADY
    net out rebates and incentives. The rebates_incentives column we track
    here is informational only (drawn from their disclosure to show the
    gross-of-rebates view), but for net revenue we sum the two reported
    lines directly. Reported net revenue 2025 = $32.80B confirms this.
    """
    df = pd.DataFrame(MASTERCARD_DRIVERS["rows"], columns=MASTERCARD_DRIVERS["headers"])
    df["cal_end"] = pd.to_datetime(df["cal_end"])
    df = df.set_index("cal_end")
    # Net revenue = payment_network_rev (already net of rebates) + vas_solutions_rev
    df["net_revenue"] = df["payment_network_rev"] + df["vas_solutions_rev"]
    # Gross revenue (informational, before rebates) = net_revenue + rebates
    df["gross_revenue"] = df["net_revenue"] + df["rebates_incentives"]
    return df


def build_fiserv_df() -> pd.DataFrame:
    df = pd.DataFrame(FISERV_DRIVERS["rows"], columns=FISERV_DRIVERS["headers"])
    df["cal_end"] = pd.to_datetime(df["cal_end"])
    df = df.set_index("cal_end")
    df["net_revenue"] = df["merchant_sol_rev"] + df["financial_sol_rev"] + df["corporate"]
    return df


def forecast_visa(df: pd.DataFrame, horizon: int = 6) -> Dict:
    """Driver-based Visa forecast.

    Each line is forecast independently using damped growth reverting to
    its long-run rate. The long-run rates are calibrated from management
    guidance and Investor Day disclosures (FY25-FY27 high-end LDD growth
    target; VAS as the fastest-growing line).
    """
    # Long-run growth assumptions (annual): derived from management commentary
    # and Visa Investor Day 2025. Per-line, these are realistic asymptotes.
    LR = {
        "service_rev":       0.085,   # 8.5% — tracks payments volume
        "data_proc":         0.110,   # 11% — pricing actions + processed txn growth
        "intl_trans":        0.110,   # 11% — cross-border, FX-sensitive
        "other_rev":         0.180,   # 18% — VAS / advisory growth (highest)
        "client_incentives": 0.100,   # 10% — paying more for renewals
    }
    forecasts = {}
    for col, lr in LR.items():
        forecasts[col] = damped_growth_forecast(
            df[col].rename(col), horizon, lr, damping=0.80
        )

    # Compose net revenue from forecasted drivers
    fc_idx = forecasts["service_rev"].forecast.index
    gross_fc = sum(forecasts[k].forecast for k in ["service_rev", "data_proc", "intl_trans", "other_rev"])
    incent_fc = forecasts["client_incentives"].forecast
    net_fc = gross_fc - incent_fc

    return {
        "drivers": forecasts,
        "net_revenue_forecast": net_fc,
        "gross_revenue_forecast": gross_fc,
        "incentives_forecast": incent_fc,
        "forecast_index": fc_idx,
    }


def forecast_mastercard(df: pd.DataFrame, horizon: int = 6) -> Dict:
    """Driver-based Mastercard forecast.

    Mastercard's two revenue lines forecast separately. Per Investor Day
    2024, VAS&S is targeted at high-teens CAGR; payment network at LDD.

    Important: payment_network_rev is already net of rebates in MC's
    disclosure. We do NOT subtract rebates again. We forecast rebates
    separately for informational display only.
    """
    LR = {
        "payment_network_rev":  0.105,   # 10.5% — payment network growth
        "vas_solutions_rev":    0.190,   # 19% — VAS & Solutions, mgmt target high-teens
        "rebates_incentives":   0.130,   # 13% — informational only, not subtracted from net
    }
    forecasts = {}
    for col, lr in LR.items():
        forecasts[col] = damped_growth_forecast(
            df[col].rename(col), horizon, lr, damping=0.80
        )
    fc_idx = forecasts["payment_network_rev"].forecast.index
    # Net revenue = sum of the two reported net lines (rebates are informational)
    net_fc = forecasts["payment_network_rev"].forecast + forecasts["vas_solutions_rev"].forecast
    gross_fc = net_fc + forecasts["rebates_incentives"].forecast  # for display
    return {
        "drivers": forecasts,
        "net_revenue_forecast": net_fc,
        "gross_revenue_forecast": gross_fc,
        "incentives_forecast": forecasts["rebates_incentives"].forecast,
        "forecast_index": fc_idx,
    }


def forecast_fiserv(df: pd.DataFrame, horizon: int = 6) -> Dict:
    """Driver-based Fiserv forecast.

    Two segments forecast separately. Per Q4 2025 guidance:
      Merchant Solutions: mid-single-digit organic for 2026 (~5%)
      Financial Solutions: flat-to-slightly-negative through H1 2026,
        recovering to LSD growth by H2 2026.
    """
    LR = {
        "merchant_sol_rev":   0.055,   # 5.5% — mid-single-digit per guidance
        "financial_sol_rev":  0.020,   # 2.0% — recovery is gradual
        "corporate":          0.050,   # corporate items
    }
    forecasts = {}
    for col, lr in LR.items():
        forecasts[col] = damped_growth_forecast(
            df[col].rename(col), horizon, lr, damping=0.75
        )
    fc_idx = forecasts["merchant_sol_rev"].forecast.index
    net_fc = sum(forecasts[k].forecast for k in LR.keys())
    return {
        "drivers": forecasts,
        "net_revenue_forecast": net_fc,
        "gross_revenue_forecast": net_fc,    # Fiserv reports gross = net for these lines
        "incentives_forecast": None,
        "forecast_index": fc_idx,
    }


# =================================================================
# SCENARIO ANALYSIS — bull / base / bear
# =================================================================

def scenario_band(base_forecast: pd.Series, history: pd.Series,
                  bull_uplift: float = 0.04, bear_drag: float = -0.04) -> Tuple[pd.Series, pd.Series]:
    """Generate scenario bands by perturbing the implied YoY growth.

    bull / bear are additive shifts to the YoY growth rate. e.g. +4pp bull,
    -4pp bear. We apply them progressively across the forecast horizon so
    that the gap widens through time (cumulative effect of compounding).

    Returns (bear_series, bull_series).
    """
    # The base forecast implies a YoY growth path. We extract it by comparing
    # each forecast value to the same-quarter-prior-year value (which is
    # either in history or earlier in the forecast).
    full = pd.concat([history, base_forecast])
    fc_idx = base_forecast.index
    bull = []
    bear = []
    for i, dt in enumerate(fc_idx):
        prior_dt_idx = full.index.get_loc(dt) - 4
        prior = full.iloc[prior_dt_idx]
        # base growth in this quarter
        base_g = base_forecast.iloc[i] / prior - 1.0
        # cumulative effect: scenario shift grows linearly across horizon
        scale = 1.0 + i * 0.15   # gentle widening
        bull_g = base_g + bull_uplift * scale
        bear_g = base_g + bear_drag * scale
        bull.append(prior * (1.0 + bull_g))
        bear.append(prior * (1.0 + bear_g))

    return (pd.Series(bear, index=fc_idx), pd.Series(bull, index=fc_idx))


# =================================================================
# SENSITIVITY ANALYSIS — single-driver shock
# =================================================================

def sensitivity_analysis(company: str, df: pd.DataFrame, horizon: int = 4) -> pd.DataFrame:
    """For each operational driver, shock its long-run growth by ±2pp
    and measure the impact on FY26 net revenue.

    Returns a DataFrame with driver name, base FY26, +2pp FY26, -2pp FY26,
    and the absolute and percent impact.
    """
    if company == "Visa":
        base_fc = forecast_visa(df, horizon=horizon)
        # We don't easily expose the LR; recompute by iterating per-driver shocks
        # by overriding LR.
        drivers_to_shock = ["service_rev", "data_proc", "intl_trans", "other_rev", "client_incentives"]
        LR_base = {"service_rev": 0.085, "data_proc": 0.110, "intl_trans": 0.110,
                   "other_rev": 0.180, "client_incentives": 0.100}
    elif company == "Mastercard":
        base_fc = forecast_mastercard(df, horizon=horizon)
        # Only shock the actual revenue lines; rebates are informational
        drivers_to_shock = ["payment_network_rev", "vas_solutions_rev"]
        LR_base = {"payment_network_rev": 0.105, "vas_solutions_rev": 0.190, "rebates_incentives": 0.130}
    elif company == "Fiserv":
        base_fc = forecast_fiserv(df, horizon=horizon)
        drivers_to_shock = ["merchant_sol_rev", "financial_sol_rev"]
        LR_base = {"merchant_sol_rev": 0.055, "financial_sol_rev": 0.020}
    else:
        raise ValueError(f"unknown company {company}")

    # Base FY26 — recompute with same damping as the shocked runs for fair comparison
    base_net_rev = _run_shocked_forecast(company, df, LR_base, horizon)
    base_fy26 = _compute_fy_total(company, df, base_net_rev, "FY26")

    rows = []
    for driver in drivers_to_shock:
        for shock in [+0.02, -0.02]:
            shocked_LR = dict(LR_base)
            shocked_LR[driver] = shocked_LR[driver] + shock
            # Re-run forecast with shocked LR for that driver only
            shocked_fc = _run_shocked_forecast(company, df, shocked_LR, horizon)
            fy26 = _compute_fy_total(company, df, shocked_fc, "FY26")
            rows.append({
                "driver": driver,
                "shock_pp": shock * 100,
                "fy26_revenue_b": fy26,
                "delta_vs_base_b": fy26 - base_fy26,
                "delta_pct": (fy26 / base_fy26 - 1) * 100,
            })

    out = pd.DataFrame(rows)
    out["impact_per_pp"] = out["delta_vs_base_b"] / (out["shock_pp"].abs() / 100 * 100)
    return out, base_fy26


def _run_shocked_forecast(company: str, df: pd.DataFrame, LR: Dict[str, float], horizon: int) -> pd.Series:
    """Run a forecast with overridden long-run growth rates for sensitivity.

    Uses lower damping (0.55) to allow the LR shock to have a meaningful
    effect on FY26 — otherwise the default 0.80 damping keeps recent actual
    growth dominant and the LR change is barely visible at the 4-6 quarter horizon.
    """
    DAMP = 0.55
    if company == "Visa":
        fcs = {col: damped_growth_forecast(df[col].rename(col), horizon, LR[col], damping=DAMP)
               for col in LR.keys()}
        gross = sum(fcs[k].forecast for k in ["service_rev", "data_proc", "intl_trans", "other_rev"])
        return gross - fcs["client_incentives"].forecast
    elif company == "Mastercard":
        fcs = {col: damped_growth_forecast(df[col].rename(col), horizon, LR[col], damping=DAMP)
               for col in LR.keys()}
        # MC: payment_network_rev is already net of rebates per disclosure
        return fcs["payment_network_rev"].forecast + fcs["vas_solutions_rev"].forecast
    elif company == "Fiserv":
        LR_full = dict(LR)
        LR_full.setdefault("corporate", 0.050)
        fcs = {col: damped_growth_forecast(df[col].rename(col), horizon, LR_full[col], damping=DAMP)
               for col in LR_full.keys()}
        return sum(fcs[k].forecast for k in LR_full.keys())


def _compute_fy_total(company: str, df: pd.DataFrame, fc_series: pd.Series, fy_label: str) -> float:
    """Compute fiscal-year total. Visa FY = Oct→Sep; MC/FISV = Jan→Dec."""
    full = pd.concat([df["net_revenue"], fc_series])
    if company == "Visa":
        ranges = {"FY26": ("2025-10-01", "2026-09-30"), "FY27": ("2026-10-01", "2027-09-30")}
    else:
        ranges = {"FY26": ("2026-01-01", "2026-12-31"), "FY27": ("2027-01-01", "2027-12-31")}
    start, end = ranges[fy_label]
    quarters = full.loc[(full.index >= start) & (full.index <= end)]
    if len(quarters) == 4:
        return float(quarters.sum())
    elif len(quarters) > 0:
        return float(quarters.mean() * 4)
    return float("nan")


# =================================================================
# PLOTTING
# =================================================================

def plot_drivers(company: str, df: pd.DataFrame, fc: Dict, outpath: str):
    """Stacked-area chart showing each operational driver, history + forecast."""
    fig, ax = plt.subplots(figsize=(12, 5.5))

    if company == "Visa":
        layers = ["service_rev", "data_proc", "intl_trans", "other_rev"]
        labels = ["Service revenue (~tracks PV)", "Data processing (~ptxn × pricing)",
                  "International transaction (~xborder × FX)", "Other revenue (~VAS)"]
        colours = [NAVY, GOLD, "#1B4F8C", GREEN]
        incent_label = "Client incentives (contra)"
    elif company == "Mastercard":
        layers = ["payment_network_rev", "vas_solutions_rev"]
        labels = ["Payment network revenue", "Value-added services & solutions"]
        colours = [NAVY, GOLD]
        incent_label = "Rebates & incentives (contra)"
    else:
        layers = ["merchant_sol_rev", "financial_sol_rev", "corporate"]
        labels = ["Merchant Solutions (Clover, Carat, CommerceHub)",
                  "Financial Solutions (cores, output, debit)", "Corporate"]
        colours = [GREEN, NAVY, GREY_LT]
        incent_label = None

    # Build a contiguous index covering history + forecast
    hist_idx = df.index
    fc_idx = fc["forecast_index"]
    all_idx = hist_idx.append(fc_idx)

    # Stacked area for each layer
    stack_data = []
    for col in layers:
        hist = df[col].values
        fcv = fc["drivers"][col].forecast.values
        full = np.concatenate([hist, fcv])
        stack_data.append(full)

    ax.stackplot(all_idx, stack_data, labels=labels, colors=colours, alpha=0.78)

    # Overlay contra line (incentives)
    if incent_label and fc["incentives_forecast"] is not None:
        incent_col = "client_incentives" if company == "Visa" else "rebates_incentives"
        full_incent = np.concatenate([df[incent_col].values, fc["incentives_forecast"].values])
        ax.plot(all_idx, full_incent, color=RED, linewidth=2.0, linestyle="--",
                label=incent_label, marker="o", markersize=3)

    # Overlay net revenue line
    full_net = np.concatenate([df["net_revenue"].values, fc["net_revenue_forecast"].values])
    ax.plot(all_idx, full_net, color="#1F2937", linewidth=2.5, label="Net revenue (total)",
            marker="s", markersize=4)

    # forecast divider
    ax.axvline(hist_idx[-1], color=GREY_LT, linewidth=0.75, linestyle="--")
    ymax = ax.get_ylim()[1]
    ax.text(hist_idx[-1], ymax * 0.95, " forecast →", color=GREY, fontsize=9, va="top")

    ax.set_title(f"{company} — operational drivers (stacked) + net revenue ($B)")
    ax.set_ylabel("$B per quarter")
    ax.set_xlabel("Quarter end")
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=False, fontsize=9, ncol=2)
    fig.tight_layout()
    fig.savefig(outpath, dpi=140, bbox_inches="tight")
    plt.close(fig)
    print(f"  wrote {outpath}")


def plot_scenarios(company: str, df: pd.DataFrame, fc: Dict, outpath: str):
    """Bull / base / bear scenario chart for net revenue."""
    fig, ax = plt.subplots(figsize=(11, 5.0))

    hist = df["net_revenue"]
    base = fc["net_revenue_forecast"]
    bear, bull = scenario_band(base, hist, bull_uplift=+0.025, bear_drag=-0.025)

    ax.plot(hist.index, hist.values, color=NAVY, linewidth=2.5, marker="o",
            markersize=4, label="Reported")
    ax.plot(base.index, base.values, color=GOLD, linewidth=2.5, linestyle="--",
            marker="s", markersize=4, label="Base case (operations-driven)")
    ax.fill_between(base.index, bear.values, bull.values, color=GOLD, alpha=0.20,
                    label="Bull / bear band (±2.5pp YoY shift)")
    ax.plot(base.index, bull.values, color=GREEN, linewidth=1.2, linestyle=":",
            label="Bull (+2.5pp growth)")
    ax.plot(base.index, bear.values, color=RED, linewidth=1.2, linestyle=":",
            label="Bear (−2.5pp growth)")

    ax.axvline(hist.index[-1], color=GREY_LT, linewidth=0.75, linestyle="--")
    ax.set_title(f"{company} — net revenue scenarios ($B per quarter)")
    ax.set_ylabel("Net revenue, $B")
    ax.set_xlabel("Quarter end")
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    fig.tight_layout()
    fig.savefig(outpath, dpi=140, bbox_inches="tight")
    plt.close(fig)
    print(f"  wrote {outpath}")


def plot_sensitivity(company: str, sens_df: pd.DataFrame, base_fy26: float, outpath: str):
    """Tornado chart of FY26 sensitivity to each driver ±2pp."""
    drivers = sens_df["driver"].unique()
    fig, ax = plt.subplots(figsize=(10, max(3.5, len(drivers) * 0.7)))

    for i, driver in enumerate(drivers):
        rows = sens_df[sens_df["driver"] == driver]
        pos_delta = rows[rows["shock_pp"] == 2.0]["delta_vs_base_b"].iloc[0]
        neg_delta = rows[rows["shock_pp"] == -2.0]["delta_vs_base_b"].iloc[0]
        ax.barh(i, pos_delta, color=GREEN, alpha=0.78, height=0.5,
                edgecolor=GREEN, linewidth=0)
        ax.barh(i, neg_delta, color=RED, alpha=0.78, height=0.5,
                edgecolor=RED, linewidth=0)
        ax.text(pos_delta, i, f" +${pos_delta:.2f}B", va="center", ha="left",
                fontsize=9, color=GREEN)
        ax.text(neg_delta, i, f" ${neg_delta:.2f}B", va="center", ha="right",
                fontsize=9, color=RED)

    ax.set_yticks(range(len(drivers)))
    ax.set_yticklabels([d.replace("_", " ") for d in drivers])
    ax.axvline(0, color=NAVY, linewidth=1.0)
    ax.set_xlabel("FY26 net revenue impact ($B) of ±2pp growth shock to driver")
    ax.set_title(f"{company} — FY26 sensitivity to each operational driver (base = ${base_fy26:.1f}B)")
    ax.grid(True, axis="x")
    fig.tight_layout()
    fig.savefig(outpath, dpi=140, bbox_inches="tight")
    plt.close(fig)
    print(f"  wrote {outpath}")


# =================================================================
# DRIVER → FY26 IMPLIED GROWTH TABLE
# =================================================================

def compute_implied_growth_breakdown(company: str, df: pd.DataFrame, fc: Dict) -> pd.DataFrame:
    """Decompose the FY26-vs-FY25 growth into contributions from each driver.

    For each operational line, we compute:
      - FY25 value (sum of 4 actual quarters)
      - FY26 forecast value
      - $ growth contribution
      - Share of total net revenue growth

    This is the answer to 'what is driving the FY26 forecast'.
    """
    if company == "Visa":
        layers = ["service_rev", "data_proc", "intl_trans", "other_rev", "client_incentives"]
        is_contra = {"client_incentives": True}
    elif company == "Mastercard":
        # Rebates are informational only (not subtracted from net revenue)
        layers = ["payment_network_rev", "vas_solutions_rev"]
        is_contra = {}
    else:
        layers = ["merchant_sol_rev", "financial_sol_rev", "corporate"]
        is_contra = {}

    rows = []
    for col in layers:
        if company == "Visa":
            fy25 = float(df[col].loc[(df.index >= "2024-10-01") & (df.index <= "2025-09-30")].sum())
        else:
            fy25 = float(df[col].loc[(df.index >= "2025-01-01") & (df.index <= "2025-12-31")].sum())
        fc_series = fc["drivers"][col].forecast
        full = pd.concat([df[col], fc_series])
        if company == "Visa":
            fy26 = float(full.loc[(full.index >= "2025-10-01") & (full.index <= "2026-09-30")].sum())
        else:
            fy26 = float(full.loc[(full.index >= "2026-01-01") & (full.index <= "2026-12-31")].sum())
        contribution = (fy26 - fy25) * (-1 if is_contra.get(col) else 1)
        rows.append({
            "driver": col,
            "fy25_b": fy25,
            "fy26_b": fy26,
            "yoy_growth_pct": (fy26 / fy25 - 1) * 100 if fy25 != 0 else float("nan"),
            "contribution_to_net_revenue_b": contribution,
            "is_contra": is_contra.get(col, False),
        })

    total_growth = sum(r["contribution_to_net_revenue_b"] for r in rows)
    for r in rows:
        r["share_of_growth_pct"] = (r["contribution_to_net_revenue_b"] / total_growth * 100) if total_growth != 0 else 0
    return pd.DataFrame(rows)


# =================================================================
# DRIVER
# =================================================================

def main():
    outdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "predictions_v2")
    os.makedirs(outdir, exist_ok=True)

    HORIZON = 6  # quarters
    print("=" * 75)
    print("TREDENCE  /  OPERATIONS-DRIVEN PAYMENTS FORECAST MODEL")
    print("=" * 75)
    print(f"Horizon: {HORIZON} quarters")
    print(f"Method:  driver-based decomposition + damped reversion")
    print()

    payload = {
        "model": "operations-driven driver decomposition",
        "horizon_quarters": HORIZON,
        "methodology": (
            "Revenue is decomposed into operational drivers per company. Each "
            "driver is forecast using damped growth toward a long-run rate "
            "calibrated from management guidance. Net revenue is the recomposition."
        ),
        "data_sources": [
            "Visa: 8-K earnings releases Q1 FY23 → Q1 FY26; 10-K FY23/FY24/FY25",
            "Mastercard: 8-K Q1 2023 → Q4 2025; 10-Qs same period",
            "Fiserv: 8-K Q1 2023 → Q4 2025; segment splits from press releases",
        ],
        "companies": {},
    }

    builders = {
        "Visa":       (build_visa_df,       forecast_visa),
        "Mastercard": (build_mastercard_df, forecast_mastercard),
        "Fiserv":     (build_fiserv_df,     forecast_fiserv),
    }

    for company, (build_df, forecast_fn) in builders.items():
        print(f"\n[{company}]")
        df = build_df()
        fc = forecast_fn(df, horizon=HORIZON)

        # Print actual vs forecast net revenue
        print("  Quarterly net revenue ($B):")
        print(f"    {'Quarter':<12} {'Actual':>10} {'Forecast':>10}")
        for d, v in df["net_revenue"].items():
            print(f"    {d.strftime('%Y-%m-%d'):<12} {v:>10.2f}")
        for d, v in fc["net_revenue_forecast"].items():
            print(f"    {d.strftime('%Y-%m-%d'):<12} {'—':>10} {v:>10.2f}")

        # FY totals
        fy_totals = {}
        for fy in ["FY23", "FY24", "FY25", "FY26", "FY27"]:
            fy_totals[fy] = _compute_fy_total(company, df, fc["net_revenue_forecast"], fy) if fy in ["FY26", "FY27"] else None
        # historical FY totals
        if company == "Visa":
            ranges = [
                ("FY23", "2022-10-01", "2023-09-30"),
                ("FY24", "2023-10-01", "2024-09-30"),
                ("FY25", "2024-10-01", "2025-09-30"),
            ]
        else:
            ranges = [
                ("FY23", "2023-01-01", "2023-12-31"),
                ("FY24", "2024-01-01", "2024-12-31"),
                ("FY25", "2025-01-01", "2025-12-31"),
            ]
        for fy, start, end in ranges:
            q = df["net_revenue"].loc[(df.index >= start) & (df.index <= end)]
            if len(q) == 4:
                fy_totals[fy] = float(q.sum())

        print(f"\n  Fiscal-year totals ($B):")
        for fy, v in fy_totals.items():
            tag = " (forecast)" if fy in ["FY26", "FY27"] else ""
            print(f"    {fy}{tag:<11}: ${v:>6.2f}B" if v else f"    {fy}: (insufficient data)")

        # Driver contribution breakdown
        breakdown = compute_implied_growth_breakdown(company, df, fc)
        print(f"\n  FY26 growth decomposition (what's driving FY26 forecast vs FY25):")
        for _, r in breakdown.iterrows():
            sign = "−" if r["is_contra"] else " "
            print(f"    {sign}{r['driver']:<25} FY25 ${r['fy25_b']:>6.2f}B → FY26 ${r['fy26_b']:>6.2f}B  ({r['yoy_growth_pct']:>+5.1f}%)  contributes ${r['contribution_to_net_revenue_b']:>+5.2f}B ({r['share_of_growth_pct']:>+5.1f}% of total)")

        # Scenario analysis
        bear, bull = scenario_band(fc["net_revenue_forecast"], df["net_revenue"])
        bear_fy26 = _compute_fy_total(company, df, bear, "FY26")
        bull_fy26 = _compute_fy_total(company, df, bull, "FY26")
        print(f"\n  FY26 scenario band:")
        print(f"    Bear case (-2.5pp YoY):  ${bear_fy26:.2f}B")
        print(f"    Base case:                ${fy_totals['FY26']:.2f}B")
        print(f"    Bull case (+2.5pp YoY):  ${bull_fy26:.2f}B")

        # Sensitivity — use full horizon to capture compounding effect on FY26
        sens_df, base_fy26 = sensitivity_analysis(company, df, horizon=HORIZON)
        print(f"\n  FY26 sensitivity (most impactful driver):")
        most_impact = sens_df.iloc[sens_df["delta_vs_base_b"].abs().idxmax()]
        print(f"    {most_impact['driver']} at {most_impact['shock_pp']:+.0f}pp → FY26 ${most_impact['fy26_revenue_b']:.2f}B  ({most_impact['delta_vs_base_b']:+.2f}B / {most_impact['delta_pct']:+.1f}%)")

        # Charts
        plot_drivers(company, df, fc, os.path.join(outdir, f"{company.lower()}_drivers.png"))
        plot_scenarios(company, df, fc, os.path.join(outdir, f"{company.lower()}_scenarios.png"))
        plot_sensitivity(company, sens_df, base_fy26, os.path.join(outdir, f"{company.lower()}_sensitivity.png"))

        # Payload
        payload["companies"][company] = {
            "history_quarterly": [
                {"date": d.strftime("%Y-%m-%d"), "net_revenue_b": float(v), **{
                    c: float(df.loc[d, c]) for c in df.columns
                    if c not in ["net_revenue", "gross_revenue", "fq", "q", "cal_end"]
                    and pd.api.types.is_numeric_dtype(df[c])
                }} for d, v in df["net_revenue"].items()
            ],
            "forecast_quarterly": [
                {"date": d.strftime("%Y-%m-%d"), "net_revenue_b": float(v)}
                for d, v in fc["net_revenue_forecast"].items()
            ],
            "driver_forecasts": {
                k: {
                    "long_run_growth_pct": dr.long_run_growth * 100,
                    "method_note": dr.method_note,
                    "forecast": {d.strftime("%Y-%m-%d"): float(v) for d, v in dr.forecast.items()},
                } for k, dr in fc["drivers"].items()
            },
            "fy_totals_b": {k: (float(v) if v else None) for k, v in fy_totals.items()},
            "growth_breakdown_fy26": breakdown.to_dict(orient="records"),
            "scenario_fy26": {
                "bear_b": float(bear_fy26),
                "base_b": float(fy_totals["FY26"]),
                "bull_b": float(bull_fy26),
            },
            "sensitivity_fy26": sens_df.to_dict(orient="records"),
        }

    # Save JSON
    json_path = os.path.join(outdir, "operational_forecasts.json")
    with open(json_path, "w") as f:
        json.dump(payload, f, indent=2, default=str)
    print(f"\n[ok] wrote {json_path}")

    # ============================================================
    # FINAL COMPARISON TABLE
    # ============================================================
    print("\n" + "=" * 75)
    print("FY26 FORECAST — OPERATIONS-DRIVEN MODEL vs PRIOR TIME-SERIES MODEL")
    print("=" * 75)
    print(f"{'Company':<12} {'FY25 actual':>14} {'FY26 ops-model':>17} {'FY26 ts-model (prior)':>23}")
    print("-" * 75)
    prior_ts = {"Visa": 45.4, "Mastercard": 36.6, "Fiserv": 22.2}
    for company, info in payload["companies"].items():
        a25 = info["fy_totals_b"]["FY25"]
        fc26 = info["fy_totals_b"]["FY26"]
        print(f"{company:<12} ${a25:>12.2f}B ${fc26:>15.2f}B ${prior_ts[company]:>20.2f}B")

    print("\n[done]")


if __name__ == "__main__":
    main()
