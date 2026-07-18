# SolarDSS-Africa 🌍☀️

### An AI Decision Support System for Localising Solar Cell Manufacturing in Sub-Saharan Africa

**Solar Innovators Research Fellowship (SIRF) — Cohort 1 · Group 2: Manufacturing Feasibility**

Authors: **Oghenefegor Favour Ugbine · Ibrahim Abubakar Adama · Vandi Jusu**
Supervisor: **Dr. Nora Baaalla** · In collaboration with **RETTI Energy Group (2026)**

---

## 🚀 Launch the Live Dashboard

### 👉 **[Click here to open SolarDSS-Africa](https://solardss-africa.onrender.com)** 👈

**https://solardss-africa.onrender.com**

No installation needed — just click the link and use it in your browser.

> ⏳ **Please be patient on the first open.** The free host puts the app to sleep after a period of inactivity, so the very first load may take **30–60 seconds** to wake up. After that it is fast. If the page looks blank at first, wait a moment and refresh.

---

## 📌 What is this?

**SolarDSS-Africa** is an interactive, AI-powered decision support system that answers two questions a solar manufacturer in Africa actually faces:

1. **Which** solar cell technology should be built first? *(Silicon PERC, TOPCon, HJT, Perovskite Solution/Vacuum, or Perovskite-Silicon Tandem)*
2. **What** would that factory actually cost to build in Nigeria, at a given size and site?

It combines two engines inside one dashboard:

| Engine | Method | What it gives you |
| --- | --- | --- |
| **MCDA Engine** | Weighted Sum Model across 6 criteria, with adjustable weights + a 600-run sensitivity sweep | A ranked feasibility score (0–100) for every technology pathway |
| **ML CAPEX Estimator** | Gradient Boosting regression trained on a literature-calibrated, bottom-up cost engine | Predicted total CAPEX (USD M), $/W, and a full category cost breakdown |

Every number the system uses lives in a **fully cited Excel workbook** (`data/SolarDSS_Africa_Database.xlsx`) — nothing is hidden in code — so any figure can be traced back to its source.

---

## 🖥️ The Dashboard

The dashboard is a [Dash](https://dash.plotly.com/) web app with **9 interactive tabs**:

🌍 Overview · ⚡ Technologies · 🎯 MCDA Engine · 💰 CAPEX Predictor · 🏭 Infrastructure · 📊 Sensitivity · 🔧 Equipment · 📂 Dataset · 📚 Data Sources

**The easiest way to use it is the live link above.** The instructions below are only for running it on your own computer.

---

## 💻 Running it on your own computer (optional)

You need **Python 3.9+** (Anaconda recommended).

### Option A — One-click setup (recommended)

This builds the database, generates the training data, trains the model, **and** launches the dashboard automatically:

```bash
# 1. Move into the project folder
cd SolarDSS_Africa_v3

# 2. Install the required libraries
pip install -r requirements.txt

# 3. Run the automated setup + launch
python run_setup.py
```

### Option B — Just run the dashboard

The trained model and data are already included in this repo, so you can skip straight to the app:

```bash
cd SolarDSS_Africa_v3
pip install -r requirements.txt
python app.py
```

Then open **http://127.0.0.1:8050** in your browser. To stop the app, press `Ctrl + C` in the terminal.

---

## 🔄 Rebuilding everything from scratch (optional)

If you edit the Excel database and want to regenerate the data and retrain the model, run the scripts in order:

```bash
python build_excel_database.py   # Step 1: build the cited Excel workbook
python data_loader.py            # Step 2: expand it into training scenarios
python train_model.py            # Step 3: train the ML CAPEX model
python app.py                    # Step 4: launch the dashboard
```

---

## 📁 Project Structure

```
SolarDSS_Africa_v3/
│
├── app.py                     # 🖥️  The interactive dashboard (run this)
├── run_setup.py               # ⚙️  One-click build + train + launch
│
├── build_excel_database.py    # Builds the cited Excel workbook
├── data_loader.py             # Expands Excel → ML training scenarios (Monte Carlo)
├── train_model.py             # Trains the Gradient Boosting CAPEX model + baseline
├── mcda_engine.py             # Weighted Sum Model + sensitivity sweep
│
├── data/
│   ├── SolarDSS_Africa_Database.xlsx   # 📊 Single source of truth (all cited data)
│   └── training_scenarios.csv          # Generated training data (2,520 scenarios)
│
├── models/
│   ├── capex_gb_model.pkl              # Trained Gradient Boosting model
│   ├── capex_component_models.pkl      # Cost-breakdown component models
│   ├── capex_lr_baseline.pkl           # Linear baseline (for comparison)
│   └── model_metrics.json              # Saved accuracy metrics
│
├── requirements.txt           # Python dependencies
├── Procfile                   # Tells the cloud host how to start the app
├── runtime.txt                # Python version for the cloud host
└── README.md                  # This file
```

---

## 🧠 How the AI Model Works

Because **no public dataset of African solar-manufacturing CAPEX exists**, the model is trained on a **literature-calibrated, bottom-up cost engine** — the same technique NREL uses in its DCAM tool. In short:

1. **Anchor** — each scenario starts from a published CAPEX range for that technology (NREL, ITRPV).
2. **Adjust** — it is multiplied by real-world factors read from the Excel workbook: economies of scale, a grid-reliability penalty, a water-salinity premium, a skills premium, cost of capital, and a humidity penalty for perovskites.
3. **Sample** — 60 Monte-Carlo draws per technology–site pair → **2,520 training scenarios** across 6 technologies × 7 sites.
4. **Train** — a **Gradient Boosting** regressor learns the relationship between 10 site/technology features and total CAPEX.

### Model performance (5-fold cross-validation)

| Model | R² | MAPE |
| --- | --- | --- |
| **Gradient Boosting** | **0.98** | ≈ 15% |
| Linear baseline | 0.62 | > 500% |

Gradient Boosting is used because the true cost structure is **non-linear and multiplicative** — economies of scale bend the cost curve, and site factors interact — which a linear model cannot capture.

> ⚠️ **Note:** SolarDSS-Africa is a **decision-support estimate, not an investment-grade quotation.** Final CAPEX figures should always be validated against direct supplier quotations.

---

## 🛠️ Tech Stack

- **Python** · **Dash** / **Plotly** (dashboard)
- **scikit-learn** (Gradient Boosting model)
- **pandas** / **NumPy** / **SciPy** (data + Monte-Carlo engine)
- **openpyxl** (cited Excel database)
- **gunicorn** + **Render** (live cloud hosting)

---

## 📚 Data & Sources

All benchmarks are drawn from real, dated, verifiable sources, including NREL (Woodhouse et al., 2023; Ramasamy et al., 2025), the ITRPV roadmap, the IEA Nigeria profile, the Lekki Free Trade Zone (LFZDC), and RETTI Energy Group's internal cost study. The full bibliography is visible inside the dashboard's **📚 Data Sources** tab and in the Excel workbook.

---

## 📄 License

Released under the **MIT License** — see the [LICENSE](LICENSE) file. Free to use, adapt, and build upon with attribution.

---

## 🙏 Acknowledgements

Developed as part of the **Solar Innovators Research Fellowship (SIRF), Cohort 1**, under the mentorship of **Dr. Nora Baaalla**, with real-world cost data and case-study support from **RETTI Energy Group**.

---

*If this project helps your work, please ⭐ star the repository.*
