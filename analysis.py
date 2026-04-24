"""
Analytics
Full KPI analysis + chart generation (matplotlib only — no network deps)
"""

import os, json
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.gridspec import GridSpec

CLEANED = os.path.join(os.path.dirname(__file__), '..', 'data', 'cleaned_data.csv')
SS_DIR  = os.path.join(os.path.dirname(__file__), '..', 'screenshots')
REPORTS = os.path.join(os.path.dirname(__file__), '..', 'reports')

SUBJECTS = ['Maths', 'Science', 'English', 'SST', 'Computer']

DARK_BG     = '#0D1117'
DARK_ACCENT = '#58A6FF'
DARK_TEXT   = '#E6EDF3'
DARK_GRID   = '#30363D'
COLORS      = ['#58A6FF','#3FB950','#F78166','#D2A8FF','#FFA657','#79C0FF']

def load():
    return pd.read_csv(CLEANED)

# ─── KPIs ──────────────────────────────────────────────────────────────────────

def compute_kpis(df):
    total  = len(df)
    passed = (df['Remarks'] == 'Pass').sum()
    kpis = {
        'Total Students'    : total,
        'Pass Count'        : int(passed),
        'Fail Count'        : int(total - passed),
        'Pass %'            : round(passed / total * 100, 2),
        'Avg Marks (Total)' : round(df['Total'].mean(), 2),
        'Avg Percentage'    : round(df['Percentage'].mean(), 2),
        'Avg Attendance'    : round(df['Attendance'].mean(), 2),
        'Highest Score'     : round(df['Percentage'].max(), 2),
        'Lowest Score'      : round(df['Percentage'].min(), 2),
        'Std Dev'           : round(df['Percentage'].std(), 2),
    }
    return kpis

def subject_stats(df):
    return df[SUBJECTS].agg(['mean','median','std','min','max']).round(2).T

def gender_stats(df):
    return df.groupby('Gender')['Percentage'].agg(['mean','count','std']).round(2)

def class_stats(df):
    return df.groupby('Class')['Percentage'].agg(['mean','count','std']).round(2).sort_index()

def attendance_correlation(df):
    corr = df['Attendance'].corr(df['Percentage'])
    return round(corr, 4)

def weak_subject(df):
    avgs = df[SUBJECTS].mean().sort_values()
    return avgs

def toppers(df, n=10):
    return df.nlargest(n, 'Percentage')[
        ['Roll_No','Name','Gender','Class','Section','Percentage','Attendance','Grade','Overall_Rank']
    ].reset_index(drop=True)

def bottom_students(df, n=10):
    return df.nsmallest(n, 'Percentage')[
        ['Roll_No','Name','Gender','Class','Section','Percentage','Attendance','Grade','Overall_Rank']
    ].reset_index(drop=True)

def intervention_students(df):
    mask = (df['Percentage'] < 40) | (df['Attendance'] < 75)
    return df[mask][['Roll_No','Name','Class','Section','Percentage','Attendance','Grade']].reset_index(drop=True)

def attendance_defaulters(df, threshold=75):
    return df[df['Attendance'] < threshold][
        ['Roll_No','Name','Class','Section','Attendance','Percentage']
    ].sort_values('Attendance').reset_index(drop=True)

# ─── Charts ───────────────────────────────────────────────────────────────────

def _dark_fig(w=12, h=6):
    fig = plt.figure(figsize=(w, h), facecolor=DARK_BG)
    return fig

def _save(fig, name):
    path = os.path.join(SS_DIR, name)
    fig.savefig(path, dpi=130, bbox_inches='tight', facecolor=fig.get_facecolor())
    plt.close(fig)
    return path

def chart_subject_avg(df):
    avgs = df[SUBJECTS].mean().round(2)
    fig, ax = plt.subplots(figsize=(10, 5), facecolor=DARK_BG)
    ax.set_facecolor(DARK_BG)
    bars = ax.bar(avgs.index, avgs.values, color=COLORS[:len(SUBJECTS)], width=0.55, zorder=3)
    ax.set_ylim(0, 110)
    ax.set_xlabel('Subject', color=DARK_TEXT, fontsize=11)
    ax.set_ylabel('Average Marks', color=DARK_TEXT, fontsize=11)
    ax.set_title('Subject-wise Average Marks', color=DARK_TEXT, fontsize=14, pad=12)
    ax.tick_params(colors=DARK_TEXT)
    ax.yaxis.grid(True, color=DARK_GRID, linestyle='--', zorder=0)
    ax.set_axisbelow(True)
    for bar, val in zip(bars, avgs.values):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height()+1.5, f'{val:.1f}',
                ha='center', va='bottom', color=DARK_TEXT, fontsize=10, fontweight='bold')
    for spine in ax.spines.values(): spine.set_color(DARK_GRID)
    fig.tight_layout()
    return _save(fig, 'dashboard_dark.png'), avgs

def chart_gender_pie(df):
    counts = df['Gender'].value_counts()
    fig, ax = plt.subplots(figsize=(7, 5), facecolor=DARK_BG)
    ax.set_facecolor(DARK_BG)
    wedges, texts, autotexts = ax.pie(
        counts, labels=counts.index, autopct='%1.1f%%', startangle=90,
        colors=['#58A6FF','#F78166'], textprops={'color': DARK_TEXT, 'fontsize': 12},
        wedgeprops={'edgecolor': DARK_BG, 'linewidth': 2})
    for at in autotexts: at.set_color(DARK_BG); at.set_fontweight('bold')
    ax.set_title('Gender Distribution', color=DARK_TEXT, fontsize=14, pad=12)
    fig.tight_layout()
    return _save(fig, 'gender_pie.png')

def chart_class_performance(df):
    stats = df.groupby('Class')['Percentage'].mean().sort_index()
    fig, ax = plt.subplots(figsize=(10, 5), facecolor=DARK_BG)
    ax.set_facecolor(DARK_BG)
    ax.plot(stats.index.astype(str), stats.values, marker='o', color=DARK_ACCENT,
            linewidth=2.5, markersize=8, zorder=3)
    ax.fill_between(range(len(stats)), stats.values, alpha=0.15, color=DARK_ACCENT)
    ax.set_xticks(range(len(stats)))
    ax.set_xticklabels([f'Class {c}' for c in stats.index])
    ax.set_xlabel('Class', color=DARK_TEXT, fontsize=11)
    ax.set_ylabel('Avg Percentage', color=DARK_TEXT, fontsize=11)
    ax.set_title('Class-wise Average Performance', color=DARK_TEXT, fontsize=14, pad=12)
    ax.tick_params(colors=DARK_TEXT)
    ax.yaxis.grid(True, color=DARK_GRID, linestyle='--', zorder=0)
    for spine in ax.spines.values(): spine.set_color(DARK_GRID)
    fig.tight_layout()
    return _save(fig, 'class_performance.png')

def chart_grade_distribution(df):
    order = ['A+','A','B','C','D','F']
    counts = df['Grade'].value_counts().reindex(order, fill_value=0)
    fig, ax = plt.subplots(figsize=(9, 5), facecolor=DARK_BG)
    ax.set_facecolor(DARK_BG)
    bars = ax.bar(counts.index, counts.values,
                  color=['#3FB950','#58A6FF','#79C0FF','#FFA657','#F78166','#FF7B72'],
                  width=0.5, zorder=3)
    ax.set_xlabel('Grade', color=DARK_TEXT, fontsize=11)
    ax.set_ylabel('Number of Students', color=DARK_TEXT, fontsize=11)
    ax.set_title('Grade Distribution', color=DARK_TEXT, fontsize=14, pad=12)
    ax.tick_params(colors=DARK_TEXT)
    ax.yaxis.grid(True, color=DARK_GRID, linestyle='--', zorder=0)
    for bar, val in zip(bars, counts.values):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height()+5, str(val),
                ha='center', va='bottom', color=DARK_TEXT, fontsize=10, fontweight='bold')
    for spine in ax.spines.values(): spine.set_color(DARK_GRID)
    fig.tight_layout()
    return _save(fig, 'grade_distribution.png')

def chart_attendance_vs_marks(df):
    sample = df.sample(min(500, len(df)), random_state=42)
    fig, ax = plt.subplots(figsize=(9, 5), facecolor=DARK_BG)
    ax.set_facecolor(DARK_BG)
    sc = ax.scatter(sample['Attendance'], sample['Percentage'],
                    c=sample['Percentage'], cmap='RdYlGn', alpha=0.6, s=18, zorder=3)
    m, b = np.polyfit(sample['Attendance'], sample['Percentage'], 1)
    xs = np.linspace(sample['Attendance'].min(), sample['Attendance'].max(), 100)
    ax.plot(xs, m*xs+b, color=DARK_ACCENT, linewidth=2, label=f'Trend (r={attendance_correlation(df)})')
    ax.set_xlabel('Attendance %', color=DARK_TEXT, fontsize=11)
    ax.set_ylabel('Score %', color=DARK_TEXT, fontsize=11)
    ax.set_title('Attendance vs Academic Performance', color=DARK_TEXT, fontsize=14, pad=12)
    ax.tick_params(colors=DARK_TEXT)
    ax.legend(facecolor=DARK_GRID, edgecolor='none', labelcolor=DARK_TEXT)
    ax.yaxis.grid(True, color=DARK_GRID, linestyle='--', zorder=0)
    ax.xaxis.grid(True, color=DARK_GRID, linestyle='--', zorder=0)
    for spine in ax.spines.values(): spine.set_color(DARK_GRID)
    cbar = fig.colorbar(sc, ax=ax, pad=0.02)
    cbar.ax.yaxis.set_tick_params(color=DARK_TEXT)
    plt.setp(cbar.ax.yaxis.get_ticklabels(), color=DARK_TEXT)
    fig.tight_layout()
    return _save(fig, 'attendance_vs_marks.png')

def chart_performance_band(df):
    order = ['Outstanding','Excellent','Good','Average','Below Average','At Risk']
    counts = df['Performance_Band'].value_counts().reindex(order, fill_value=0)
    fig, ax = plt.subplots(figsize=(10, 5), facecolor=DARK_BG)
    ax.set_facecolor(DARK_BG)
    band_colors = ['#3FB950','#58A6FF','#79C0FF','#FFA657','#F78166','#FF7B72']
    bars = ax.barh(counts.index[::-1], counts.values[::-1], color=band_colors[::-1], height=0.55, zorder=3)
    ax.set_xlabel('Number of Students', color=DARK_TEXT, fontsize=11)
    ax.set_title('Performance Band Distribution', color=DARK_TEXT, fontsize=14, pad=12)
    ax.tick_params(colors=DARK_TEXT)
    ax.xaxis.grid(True, color=DARK_GRID, linestyle='--', zorder=0)
    for bar, val in zip(bars, counts.values[::-1]):
        ax.text(bar.get_width()+8, bar.get_y()+bar.get_height()/2, str(val),
                va='center', color=DARK_TEXT, fontsize=10, fontweight='bold')
    for spine in ax.spines.values(): spine.set_color(DARK_GRID)
    fig.tight_layout()
    return _save(fig, 'dashboard_light.png')

def chart_subject_heatmap(df):
    corr = df[SUBJECTS + ['Percentage','Attendance']].corr().round(2)
    fig, ax = plt.subplots(figsize=(8, 6), facecolor=DARK_BG)
    ax.set_facecolor(DARK_BG)
    labels = corr.columns.tolist()
    im = ax.imshow(corr.values, cmap='RdYlGn', vmin=-1, vmax=1, aspect='auto')
    ax.set_xticks(range(len(labels))); ax.set_yticks(range(len(labels)))
    ax.set_xticklabels(labels, rotation=45, ha='right', color=DARK_TEXT, fontsize=9)
    ax.set_yticklabels(labels, color=DARK_TEXT, fontsize=9)
    for i in range(len(labels)):
        for j in range(len(labels)):
            ax.text(j, i, f'{corr.values[i,j]:.2f}', ha='center', va='center',
                    color='black' if abs(corr.values[i,j]) > 0.5 else DARK_TEXT, fontsize=8)
    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.ax.yaxis.set_tick_params(color=DARK_TEXT)
    plt.setp(cbar.ax.yaxis.get_ticklabels(), color=DARK_TEXT)
    ax.set_title('Subject Correlation Heatmap', color=DARK_TEXT, fontsize=13, pad=12)
    fig.tight_layout()
    return _save(fig, 'subject_heatmap.png')

def run_analysis():
    df = load()
    kpis = compute_kpis(df)
    print("\n=== KEY PERFORMANCE INDICATORS ===")
    for k, v in kpis.items(): print(f"  {k:<28} : {v}")

    print("\n=== SUBJECT AVERAGES ===")
    print(subject_stats(df)[['mean','median','std']].to_string())

    print("\n=== GENDER PERFORMANCE ===")
    print(gender_stats(df).to_string())

    print("\n=== ATTENDANCE CORRELATION WITH MARKS ===")
    print(f"  Pearson r = {attendance_correlation(df)}")

    print("\n=== WEAK SUBJECTS (ascending avg) ===")
    print(weak_subject(df).to_string())

    print("\n=== TOP 10 TOPPERS ===")
    print(toppers(df).to_string(index=False))

    print("\n=== STUDENTS NEEDING INTERVENTION ===")
    iv = intervention_students(df)
    print(f"  {len(iv)} students flagged")

    print("\n=== GENERATING CHARTS ===")
    chart_subject_avg(df)
    chart_gender_pie(df)
    chart_class_performance(df)
    chart_grade_distribution(df)
    chart_attendance_vs_marks(df)
    chart_performance_band(df)
    chart_subject_heatmap(df)
    print("  Charts saved to /screenshots/")

    return df, kpis

if __name__ == '__main__':
    run_analysis()
