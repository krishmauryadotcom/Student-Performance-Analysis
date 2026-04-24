"""
ML Prediction
Topper Prediction — Logistic Regression + Random Forest
"""

import os, warnings
warnings.filterwarnings('ignore')

import pandas as pd
import numpy as np
from sklearn.ensemble import RandomForestClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import train_test_split, cross_val_score
from sklearn.preprocessing import StandardScaler
from sklearn.metrics import classification_report, roc_auc_score

CLEANED = os.path.join(os.path.dirname(__file__), '..', 'data', 'cleaned_data.csv')
OUT_CSV = os.path.join(os.path.dirname(__file__), '..', 'data', 'predictions.csv')

SUBJECTS  = ['Maths', 'Science', 'English', 'SST', 'Computer']
FEATURES  = SUBJECTS + ['Attendance']

def run_prediction():
    df = pd.read_csv(CLEANED)

    # Target: top 15% scorers
    threshold = df['Percentage'].quantile(0.85)
    df['Is_Topper'] = (df['Percentage'] >= threshold).astype(int)

    X = df[FEATURES].fillna(df[FEATURES].median())
    y = df['Is_Topper']

    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=42, stratify=y)

    scaler = StandardScaler()
    X_train_s = scaler.fit_transform(X_train)
    X_test_s  = scaler.transform(X_test)
    X_all_s   = scaler.transform(X)

    # ── Logistic Regression ──────────────────────────────────────
    lr = LogisticRegression(max_iter=500, random_state=42, class_weight='balanced')
    lr.fit(X_train_s, y_train)
    lr_proba  = lr.predict_proba(X_all_s)[:, 1]
    lr_auc    = roc_auc_score(y_test, lr.predict_proba(X_test_s)[:, 1])
    lr_cv     = cross_val_score(lr, X_all_s, y, cv=5, scoring='roc_auc').mean()

    # ── Random Forest ────────────────────────────────────────────
    rf = RandomForestClassifier(n_estimators=200, max_depth=8,
                                random_state=42, class_weight='balanced', n_jobs=-1)
    rf.fit(X_train, y_train)
    rf_proba  = rf.predict_proba(X)[:, 1]
    rf_auc    = roc_auc_score(y_test, rf.predict_proba(X_test)[:, 1])
    rf_cv     = cross_val_score(rf, X, y, cv=5, scoring='roc_auc').mean()

    # ── Ensemble probability (avg) ───────────────────────────────
    ensemble_proba = (lr_proba + rf_proba) / 2

    df['LR_Topper_Prob']  = (lr_proba * 100).round(2)
    df['RF_Topper_Prob']  = (rf_proba * 100).round(2)
    df['Topper_Prob_%']   = (ensemble_proba * 100).round(2)
    df['Predicted_Topper'] = (ensemble_proba >= 0.5).astype(int)

    # ── Risk Flag ────────────────────────────────────────────────
    def risk_label(row):
        if row['Percentage'] < 33: return 'Critical'
        if row['Percentage'] < 45 or row['Attendance'] < 70: return 'High Risk'
        if row['Percentage'] < 60 or row['Attendance'] < 80: return 'Moderate Risk'
        return 'Stable'
    df['Risk_Category'] = df.apply(risk_label, axis=1)

    df.to_csv(OUT_CSV, index=False)

    print("=" * 55)
    print("  PREDICTION MODEL RESULTS")
    print("=" * 55)
    print(f"  Target (top 15% threshold) : {threshold:.2f}%")
    print(f"  Total toppers (actual)     : {y.sum()}")
    print(f"  Logistic Regression AUC    : {lr_auc:.4f}  (CV: {lr_cv:.4f})")
    print(f"  Random Forest AUC          : {rf_auc:.4f}  (CV: {rf_cv:.4f})")
    print()
    print("  Feature Importances (RF):")
    for feat, imp in sorted(zip(FEATURES, rf.feature_importances_), key=lambda x: -x[1]):
        print(f"    {feat:<20} : {imp:.4f}")
    print()
    print("  Risk Distribution:")
    print(df['Risk_Category'].value_counts().to_string())
    print()
    print(f"  Predictions saved to: {OUT_CSV}")
    print("=" * 55)
    return df

if __name__ == '__main__':
    run_prediction()
