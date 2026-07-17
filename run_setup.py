#!/usr/bin/env python3
"""
SolarDSS-Africa: One-Click Setup & Launch  (Excel-Driven Edition)
==================================================================
Builds the real-data Excel database, expands it into training scenarios,
trains the ML model, then launches the dashboard.

Usage:
    python run_setup.py
"""
import subprocess, sys, time
from pathlib import Path

def run(cmd, desc):
    print(f"\n{'='*60}")
    print(f"  {desc}")
    print(f"{'='*60}")
    r = subprocess.run([sys.executable] + cmd)
    if r.returncode != 0:
        print(f"\n[ERROR] Step failed: {desc}")
        sys.exit(1)
    print(f"\n[OK] {desc} — complete.")

def main():
    print("\n" + "="*60)
    print("  SolarDSS-Africa  —  Automated Setup (Excel-Driven)")
    print("  SIRF Cohort 1 | Group 2: Manufacturing Feasibility")
    print("="*60)

    steps = [
        (["build_excel_database.py"], "Step 1/3: Building real-data Excel database..."),
        (["data_loader.py"],          "Step 2/3: Generating training scenarios from Excel..."),
        (["train_model.py"],          "Step 3/3: Training ML CAPEX model..."),
    ]

    if Path("data/SolarDSS_Africa_Database.xlsx").exists():
        choice = input("\nExcel database already exists. Rebuild? [y/N]: ").strip().lower()
        if choice != "y":
            steps = [s for s in steps if "build_excel" not in s[0][0]]

    if Path("data/training_scenarios.csv").exists():
        choice = input("Training scenarios already exist. Regenerate? [y/N]: ").strip().lower()
        if choice != "y":
            steps = [s for s in steps if "data_loader" not in s[0][0]]

    if Path("models/capex_gb_model.pkl").exists():
        choice = input("Model already trained. Retrain? [y/N]: ").strip().lower()
        if choice != "y":
            steps = [s for s in steps if "train_model" not in s[0][0]]

    for cmd, desc in steps:
        run(cmd, desc)

    print("\n" + "="*60)
    print("  SETUP COMPLETE")
    print("="*60)
    print("\n  Launching SolarDSS-Africa dashboard...")
    print("  Open your browser at:  http://127.0.0.1:8050")
    print("  Press  Ctrl+C  to stop the server.\n")

    time.sleep(1)
    subprocess.run([sys.executable, "app.py"])

if __name__ == "__main__":
    main()
