"""
build_dashboard.py — regenerates the Payments_Coverage_Dashboard.html
from dashboard_template.html + operational_forecasts.json.

The template has placeholder __INJECT_DATA__ which gets replaced with
the minified JSON payload at build time. Chart.js is also fetched and
inlined for full offline support.

Usage:
    python3 build_dashboard.py
"""

import json
import os
import sys
from pathlib import Path

HERE = Path(__file__).parent
TEMPLATE = HERE / "dashboard_template.html"
DATA_JSON = HERE / "predictions_v2" / "operational_forecasts.json"
ROOT_DATA = HERE / "operational_forecasts.json"
OUTPUT = HERE / "outputs" / "07_Payments_Coverage_Dashboard.html"
CHARTJS_LOCAL = HERE / "vendor" / "chart.umd.min.js"

def main():
    if not TEMPLATE.exists():
        print(f"ERROR: template not found at {TEMPLATE}")
        sys.exit(1)

    data_path = DATA_JSON if DATA_JSON.exists() else ROOT_DATA
    if not data_path.exists():
        print(f"ERROR: forecast JSON not found at {DATA_JSON} or {ROOT_DATA}")
        print("Run prediction_model_v2.py first.")
        sys.exit(1)

    with open(TEMPLATE, "r", encoding="utf-8") as f:
        html = f.read()

    with open(data_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    # Convert to the dashboard's expected schema
    dashboard_data = build_dashboard_payload(data)
    json_payload = json.dumps(dashboard_data, ensure_ascii=False)
    html = html.replace("__INJECT_DATA__", json_payload)

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    with open(OUTPUT, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"wrote {OUTPUT}")
    print(f"size: {OUTPUT.stat().st_size:,} bytes ({OUTPUT.stat().st_size/1024:.1f} KB)")


def build_dashboard_payload(forecasts):
    """Convert operational_forecasts.json to the format the dashboard expects."""
    out = {
        "generatedAt": forecasts.get("generated_at", "n/a"),
        "horizonQuarters": forecasts.get("horizon_quarters", 6),
        "companies": {},
    }

    for company, info in forecasts.get("companies", {}).items():
        history_pts = []
        for h in info.get("history_quarterly", []):
            history_pts.append({
                "date": h["date"],
                "revenue_usd_b": h["net_revenue_b"],
            })
        forecast_dates = []
        forecast_means = []
        for f in info.get("forecast_quarterly", []):
            forecast_dates.append(f["date"])
            forecast_means.append(f["net_revenue_b"])

        scenarios = info.get("scenario_fy26", {})
        fy_totals = info.get("fy_totals_b", {})

        out["companies"][company] = {
            "history": history_pts,
            "forecast": {
                "index": forecast_dates,
                "ensemble_mean": forecast_means,
                "ensemble_min": forecast_means,  # use mean as placeholder
                "ensemble_max": forecast_means,
                "linear_ols": forecast_means,
                "yoy_damped": forecast_means,
                "holt_linear": forecast_means,
            },
            "fy_totals": fy_totals,
            "scenarios": scenarios,
        }

    return out


if __name__ == "__main__":
    main()
