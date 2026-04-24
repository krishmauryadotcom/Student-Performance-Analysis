"""
Data Cleaning
Student Performance Analysis — Data Cleaning Pipeline
"""

import pandas as pd
import numpy as np
import os

RAW_PATH = os.path.join(os.path.dirname(__file__), '..', 'data', 'raw_data.csv')
OUT_PATH  = os.path.join(os.path.dirname(__file__), '..', 'data', 'cleaned_data.csv')

def clean():
    df = pd.read_csv(RAW_PATH)
    summary = {}
    summary['rows_before'] = len(df)

    # --- Duplicates ---
    before_dup = len(df)
    df.drop_duplicates(subset='Roll_No', keep='first', inplace=True)
    summary['duplicates_removed'] = before_dup - len(df)

    # --- Standardise Grade labels ---
    grade_map = {'a': 'A', 'b': 'B', 'c': 'C', 'd': 'D', 'Fail': 'F'}
    df['Grade'] = df['Grade'].str.strip().replace(grade_map)

    # --- Standardise Gender ---
    df['Gender'] = df['Gender'].str.strip().str.title()

    # --- Subject columns: Maths, Science, English  (stored as strings; may contain 'AB' = absent) ---
    subject_str_cols = ['Maths', 'Science', 'English']
    missing_fixed = 0
    for col in subject_str_cols:
        df[col] = df[col].astype(str).str.strip()
        # Flag 'AB' or blank as absent → treat as 0 for totals (real-world practice)
        absent_mask = df[col].isin(['AB', '', 'nan', 'NaN', 'None'])
        missing_fixed += absent_mask.sum()
        df.loc[absent_mask, col] = np.nan
        df[col] = pd.to_numeric(df[col], errors='coerce')

    # Remaining numeric subject cols
    numeric_cols = ['Maths', 'Science', 'English', 'SST', 'Computer']

    # --- Clamp marks 0–100 ---
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors='coerce')
        invalid = (df[col] < 0) | (df[col] > 100)
        missing_fixed += int(invalid.sum())
        df.loc[invalid, col] = np.nan

    # --- Fill remaining NaN marks with subject median ---
    for col in numeric_cols:
        median_val = df[col].median()
        null_count = df[col].isna().sum()
        missing_fixed += int(null_count)
        df[col].fillna(median_val, inplace=True)
        df[col] = df[col].round(1)

    summary['missing_values_fixed'] = missing_fixed

    # --- Recalculate Total, Percentage ---
    df['Total']      = df[numeric_cols].sum(axis=1).round(1)
    df['Percentage'] = (df['Total'] / 500 * 100).round(2)

    # --- Attendance sanity check ---
    df['Attendance'] = pd.to_numeric(df['Attendance'], errors='coerce')
    df['Attendance'] = df['Attendance'].clip(0, 100)
    df['Attendance'].fillna(df['Attendance'].median(), inplace=True)

    # --- Recalculate Grade ---
    def assign_grade(p):
        if p >= 90: return 'A+'
        elif p >= 75: return 'A'
        elif p >= 60: return 'B'
        elif p >= 45: return 'C'
        elif p >= 33: return 'D'
        else: return 'F'

    df['Grade'] = df['Percentage'].apply(assign_grade)

    # --- Recalculate Remarks ---
    df['Remarks'] = df['Percentage'].apply(lambda p: 'Pass' if p >= 33 else 'Fail')

    # --- Class-wise Rank ---
    df['Class_Rank'] = df.groupby('Class')['Percentage'].rank(method='min', ascending=False).astype(int)

    # --- Overall Rank ---
    df['Overall_Rank'] = df['Percentage'].rank(method='min', ascending=False).astype(int)

    # --- Performance Band ---
    def band(p):
        if p >= 90: return 'Outstanding'
        elif p >= 75: return 'Excellent'
        elif p >= 60: return 'Good'
        elif p >= 45: return 'Average'
        elif p >= 33: return 'Below Average'
        else: return 'At Risk'
    df['Performance_Band'] = df['Percentage'].apply(band)

    summary['rows_after']  = len(df)

    df.to_csv(OUT_PATH, index=False)

    print("=" * 55)
    print("  DATA CLEANING SUMMARY")
    print("=" * 55)
    print(f"  Rows before cleaning      : {summary['rows_before']}")
    print(f"  Duplicates removed        : {summary['duplicates_removed']}")
    print(f"  Missing/invalid values    : {summary['missing_values_fixed']}")
    print(f"  Rows after cleaning       : {summary['rows_after']}")
    print(f"  Cleaned file saved to     : {OUT_PATH}")
    print("=" * 55)
    return df, summary

if __name__ == '__main__':
    clean()
