"""
Pipeline Script
Runs all steps in sequence: Clean → Analyse → Predict → Dashboard → Reports
"""

import os, sys, time

BASE = os.path.dirname(__file__)
sys.path.insert(0, os.path.join(BASE, 'scripts'))

def run_step(title, fn):
    print(f"\n{'='*60}")
    print(f"  {title}")
    print('='*60)
    t0 = time.time()
    result = fn()
    print(f"  ⏱  Completed in {time.time()-t0:.1f}s")
    return result

def main():
    print("\n" + "="*60)
    print("  STUDENT PERFORMANCE ANALYSIS — FULL PIPELINE")
    print("  Executing all 8 Agents")
    print("="*60)

    from scripts.clean_data      import clean
    from scripts.analysis        import run_analysis
    from scripts.prediction      import run_prediction
    from scripts.build_dashboard import build_dashboard
    from scripts.generate_reports import generate_all_reports

    run_step("AGENT 1+2 | Data Import & Cleaning",    clean)
    run_step("AGENT 3   | Analytics Engine",           run_analysis)
    run_step("AGENT 4   | ML Topper Prediction",       run_prediction)
    run_step("AGENT 5   | Excel Dashboard Builder",    build_dashboard)
    run_step("AGENT 6   | Report Generator",           generate_all_reports)

    print("\n" + "="*60)
    print("  ✅  ALL AGENTS COMPLETE")
    print("  Outputs:")
    print("    dashboard/Student_Performance_Dashboard.xlsx")
    print("    reports/Student_Performance_Reports.xlsx")
    print("    data/cleaned_data.csv")
    print("    data/predictions.csv")
    print("    screenshots/ (7 chart images)")
    print("="*60 + "\n")

if __name__ == '__main__':
    main()
