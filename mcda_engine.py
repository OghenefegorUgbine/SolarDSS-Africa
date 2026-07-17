#!/usr/bin/env python3
"""
=============================================================================
SolarDSS-Africa: MCDA Engine  (Excel-Driven)
=============================================================================
Section 3.6.1: Multi-Criteria Decision Analysis (MCDA) Framework
Weighted Sum Model (WSM) for solar cell technology pathway selection.

All technology parameters are loaded from
data/SolarDSS_Africa_Database.xlsx -> Technology_Benchmarks sheet.
Nothing about a technology's CAPEX, efficiency, yield, maturity, or
certification status is hardcoded here -- it all traces back to the real,
cited sources in that workbook.
=============================================================================
"""
import numpy as np
import pandas as pd
from pathlib import Path

XLSX_PATH = Path("data/SolarDSS_Africa_Database.xlsx")

TECH_COLORS = {
    "Si PERC":                    "#2196F3",
    "Si TOPCon":                  "#FF9800",
    "Si HJT":                     "#4CAF50",
    "Perovskite Solution":        "#9C27B0",
    "Perovskite Vacuum":          "#F44336",
    "Perovskite-Silicon Tandem":  "#00BCD4",
}

# Default WSM weights (Section 3.6.1)
DEFAULT_WEIGHTS = {
    "CAPEX Intensity":        0.25,
    "Manufacturing Yield":    0.25,
    "Infrastructure Fit":     0.20,
    "Technology Maturity":    0.15,
    "Supplier Accessibility": 0.10,
    "Local Skills Fit":       0.05,
}

CRITERIA_INFO = {
    "CAPEX Intensity":        {"desc": "Total capital expenditure per watt (lower -> better)", "better": "lower"},
    "Manufacturing Yield":    {"desc": "First-pass production yield rate (higher -> better)",  "better": "higher"},
    "Infrastructure Fit":     {"desc": "Compatibility with Nigerian power/water/cleanroom",     "better": "higher"},
    "Technology Maturity":    {"desc": "Commercial readiness and track record at scale",         "better": "higher"},
    "Supplier Accessibility": {"desc": "Equipment suppliers and service support in Africa",      "better": "higher"},
    "Local Skills Fit":       {"desc": "Ease of training the Nigerian engineering workforce",    "better": "higher"},
}


def _load_tech_dict():
    """Load Technology_Benchmarks sheet and build the internal TECH dict."""
    df = pd.read_excel(XLSX_PATH, sheet_name="Technology_Benchmarks").set_index("Technology")
    tech = {}
    for name, row in df.iterrows():
        capex_lo, capex_hi = row["CAPEX_Low_USD_per_W"], row["CAPEX_High_USD_per_W"]
        yld_lo, yld_hi = row["First_Pass_Yield_Low_pct"], row["First_Pass_Yield_High_pct"]
        tech[name] = {
            "capex_mid":       (capex_lo + capex_hi) / 2,
            "yield_pct":       (yld_lo + yld_hi) / 2,
            "efficiency":      (row["Efficiency_Low_pct"] + row["Efficiency_High_pct"]) / 2,
            "maturity":        int(row["Technology_Maturity_1to5"]),
            "process_temp":    int(row["Process_Temp_C"]),
            "humidity_sens":   int(row["Humidity_Sensitivity_1to5"]),
            "iec_cert":        row["IEC_61215_Certified"] == "Yes",
            "stability_yr":    int(row["Module_Stability_Years"]),
            "n_suppliers":     int(row["Technology_Maturity_1to5"]) * 5,  # proxy from maturity
            "market_share":    row["Global_Market_Share_2025_pct"],
            "capex_range":     f"${capex_lo:.2f}-${capex_hi:.2f}/W",
            "yield_range":     f"{yld_lo:.0f}-{yld_hi:.0f}%",
            "color":           TECH_COLORS.get(name, "#888888"),
            "source":          row["Source"],
            "source_url":      row["Source_URL"],
        }
    return tech


TECH = _load_tech_dict()
TECHS = list(TECH.keys())

# China supplier accessibility proxy (from Equipment_Specifications real supplier count)
_CN_SUPPLIER_MAP = {
    "Si PERC": 15, "Si TOPCon": 12, "Si HJT": 7,
    "Perovskite Solution": 3, "Perovskite Vacuum": 2,
    "Perovskite-Silicon Tandem": 4,   # Suzhou Maxwell $506M tandem equipment facility
}


def _norm(vals, higher_is_better=True):
    vmin, vmax = min(vals), max(vals)
    if vmax == vmin:
        return [50.0] * len(vals)
    n = [(v - vmin) / (vmax - vmin) * 100 for v in vals]
    return n if higher_is_better else [100 - x for x in n]


def _infra_score(tech_name):
    """Infrastructure fit score for Nigerian LFTZ context (Section 2.4.5)."""
    t = TECH[tech_name]
    score = 100.0
    if t["process_temp"] > 500:
        score -= 28       # Millisecond outage -> batch loss risk
    else:
        score -= 10
    hpen = {1: 0, 2: 8, 3: 18, 4: 28, 5: 42}
    score -= hpen.get(t["humidity_sens"], 0)
    if t["process_temp"] < 200:
        score += 12
    elif t["process_temp"] > 800:
        score -= 8
    if t["iec_cert"]:
        score += 6
    score += 14   # LFTZ dedicated gas plant partially offsets grid issue
    return float(np.clip(score, 0, 100))


def _supplier_score(tech_name):
    """Supplier accessibility for Sub-Saharan Africa deployment (Section 4.3)."""
    t = TECH[tech_name]
    base = min(100, t["n_suppliers"] * 3.8)
    mat_b = t["maturity"] * 8
    cn_b = _CN_SUPPLIER_MAP.get(tech_name, 3) * 2.2
    return float(np.clip((base + mat_b + cn_b) / 3, 0, 100))


def _skills_score(tech_name):
    """Local skills fit against Nigerian technical workforce (Section 2.4.5)."""
    t = TECH[tech_name]
    # Training weeks proxy from maturity: mature tech = easier to train (fewer weeks)
    training_wk = 12 + (5 - t["maturity"]) * 4.5
    max_wk = 30
    base = (1 - (training_wk - 12) / (max_wk - 12)) * 70
    temp_b = max(0, (900 - t["process_temp"]) / 900 * 20)
    mat_b = t["maturity"] * 2
    return float(np.clip(base + temp_b + mat_b, 0, 100))


def compute_scores(weights=None):
    """
    Compute WSM MCDA scores for all technology pathways loaded from Excel.
    Returns (scores_df, normalised_weights_dict).
    """
    if weights is None:
        weights = DEFAULT_WEIGHTS.copy()
    tw = sum(weights.values())
    w = {k: v / tw for k, v in weights.items()}

    raw = {t: {} for t in TECHS}

    capex_n = _norm([TECH[t]["capex_mid"] for t in TECHS], higher_is_better=False)
    yield_n = _norm([TECH[t]["yield_pct"] for t in TECHS], higher_is_better=True)
    mat_n   = _norm([TECH[t]["maturity"]  for t in TECHS], higher_is_better=True)

    for i, t in enumerate(TECHS):
        raw[t]["CAPEX Intensity"]        = capex_n[i]
        raw[t]["Manufacturing Yield"]    = yield_n[i]
        raw[t]["Infrastructure Fit"]     = _infra_score(t)
        raw[t]["Technology Maturity"]    = mat_n[i]
        raw[t]["Supplier Accessibility"] = _supplier_score(t)
        raw[t]["Local Skills Fit"]       = _skills_score(t)
        raw[t]["Composite Score"]        = round(sum(raw[t][c] * w[c] for c in w), 2)

    rows = []
    for t in TECHS:
        rows.append({
            "Technology":      t,
            **raw[t],
            "CAPEX Range":     TECH[t]["capex_range"],
            "Yield Range":     TECH[t]["yield_range"],
            "IEC 61215":       "Yes" if TECH[t]["iec_cert"] else "No",
            "Stability (yrs)": TECH[t]["stability_yr"],
            "Efficiency (%)":  round(TECH[t]["efficiency"], 1),
            "Color":           TECH[t]["color"],
        })

    df = (pd.DataFrame(rows)
            .sort_values("Composite Score", ascending=False)
            .reset_index(drop=True))
    df["Rank"] = df.index + 1
    return df, w


def sensitivity_sweep(n=600):
    """
    Sweep n random weight sets (Dirichlet) and record which technology
    ranks #1. Returns (detail_df, stability_pct_dict).
    """
    criteria = list(DEFAULT_WEIGHTS.keys())
    rows = []
    for _ in range(n):
        w = dict(zip(criteria, np.random.dirichlet(np.ones(len(criteria)))))
        df, _ = compute_scores(w)
        rows.append({"top_tech": df.iloc[0]["Technology"], **w})
    sens_df = pd.DataFrame(rows)
    stability = (sens_df["top_tech"].value_counts() / n * 100).to_dict()
    for t in TECHS:
        stability.setdefault(t, 0.0)
    return sens_df, stability


if __name__ == "__main__":
    print("=" * 70)
    print("  SolarDSS-Africa -- MCDA Engine Test (Excel-Driven)")
    print("=" * 70)
    print(f"\nLoaded {len(TECHS)} technologies from Excel:")
    for t in TECHS:
        print(f"  - {t:30s} CAPEX mid=${TECH[t]['capex_mid']:.3f}/W  "
              f"yield={TECH[t]['yield_pct']:.1f}%  maturity={TECH[t]['maturity']}/5")

    df, _ = compute_scores()
    cols = ["Rank", "Technology", "CAPEX Intensity", "Manufacturing Yield",
            "Infrastructure Fit", "Technology Maturity",
            "Supplier Accessibility", "Local Skills Fit", "Composite Score"]
    print("\n" + df[cols].to_string(index=False))

    print("\n[Sensitivity sweep - 600 random weight sets]")
    _, stab = sensitivity_sweep(600)
    for tech, pct in sorted(stab.items(), key=lambda x: -x[1]):
        bar = "#" * int(pct / 3)
        print(f"  {tech:<30} {pct:5.1f}%  {bar}")
