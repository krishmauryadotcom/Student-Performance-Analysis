"""Report Automation
Generates all downloadable reports as formatted Excel files
"""

import os
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime

BASE     = os.path.join(os.path.dirname(__file__), '..')
DATA_DIR = os.path.join(BASE, 'data')
REP_DIR  = os.path.join(BASE, 'reports')

SUBJECTS = ['Maths', 'Science', 'English', 'SST', 'Computer']

def _font(name='Calibri', size=11, bold=False, color='000000', italic=False):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)

def _fill(hex_color):
    return PatternFill('solid', fgColor=hex_color)

def _align(h='left', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _border(color='CCCCCC', style='thin'):
    s = Side(border_style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _hdr_cell(ws, row, col, text, bg='1F4E79', fg='FFFFFF', size=10, width=None):
    c = ws.cell(row, col, text)
    c.font      = _font(size=size, bold=True, color=fg)
    c.fill      = _fill(bg)
    c.alignment = _align('center')
    c.border    = _border()
    if width:
        ws.column_dimensions[get_column_letter(col)].width = width
    return c

def _data_cell(ws, row, col, val, bg='FFFFFF', color='222222', bold=False, align_h='left'):
    c = ws.cell(row, col, val)
    c.font      = _font(size=9, bold=bold, color=color)
    c.fill      = _fill(bg)
    c.alignment = _align(align_h)
    c.border    = _border()
    return c

def _report_title(ws, title, subtitle=''):
    ws.merge_cells('A1:L1')
    c = ws.cell(1, 1, title)
    c.font      = _font(size=15, bold=True, color='FFFFFF')
    c.fill      = _fill('1F4E79')
    c.alignment = _align('center', 'center')
    ws.row_dimensions[1].height = 28
    if subtitle:
        ws.merge_cells('A2:L2')
        sc = ws.cell(2, 1, subtitle)
        sc.font      = _font(size=9, italic=True, color='666666')
        sc.fill      = _fill('EBF3FB')
        sc.alignment = _align('center')
        ws.row_dimensions[2].height = 16

def _meta_row(ws, row):
    ws.merge_cells(f'A{row}:L{row}')
    c = ws.cell(row, 1, f'Generated: {datetime.datetime.now().strftime("%d %B %Y, %H:%M")}  |  Student Performance Analysis Dashboard')
    c.font      = _font(size=8, italic=True, color='888888')
    c.alignment = _align('right')
    ws.row_dimensions[row].height = 14

# ─────────────────────────────────────────────────────────────────────────────
# Report 1: Topper Report
# ─────────────────────────────────────────────────────────────────────────────
def report_toppers(df, wb):
    ws = wb.create_sheet('Topper_Report')
    ws.sheet_view.showGridLines = False

    _report_title(ws, '🏆  TOPPER REPORT — TOP 50 STUDENTS', 'Ranked by Overall Percentage Score')
    _meta_row(ws, 3)

    headers = ['Rank','Roll No','Student Name','Gender','Class','Section',
               'Maths','Science','English','SST','Computer','Total','Score %','Attendance','Grade']
    widths  = [6, 9, 22, 8, 7, 8, 8, 9, 9, 7, 10, 7, 9, 12, 8]
    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        _hdr_cell(ws, 5, ci, h, width=w)

    top50 = df.nlargest(50, 'Percentage').reset_index(drop=True)
    medal_bg = {'1':'FFF9E0','2':'F5F5F5','3':'FFF4EE'}
    for i, (_, row) in enumerate(top50.iterrows(), 1):
        rank_str = f'#{i}'
        bg = medal_bg.get(str(i), 'F7FBFF' if i % 2 == 0 else 'FFFFFF')
        score_col = 'C00000' if i == 1 else '1F4E79' if i <= 3 else '1A7F37' if i <= 10 else '000000'
        vals = [rank_str, row['Roll_No'], row['Name'], row['Gender'],
                f"Cl {int(row['Class'])}", row['Section'],
                row['Maths'], row['Science'], row['English'],
                row['SST'], row['Computer'], row['Total'],
                f"{row['Percentage']:.1f}%", f"{row['Attendance']:.1f}%", row['Grade']]
        for ci, v in enumerate(vals, 1):
            bg_use = bg
            col_use = score_col if ci == 13 else '000000'
            bold_use = (ci in [1, 3, 13])
            _data_cell(ws, i+5, ci, v, bg=bg_use, color=col_use, bold=bold_use,
                      align_h='center' if ci not in [3] else 'left')

    # Summary box at bottom
    r = len(top50) + 8
    ws.cell(r, 1, 'SUMMARY STATISTICS').font = _font(size=10, bold=True, color='1F4E79')
    ws.merge_cells(f'A{r}:D{r}')
    r += 1
    for label, val in [
        ('Top scorer', f"{top50.iloc[0]['Name']} ({top50.iloc[0]['Percentage']:.1f}%)"),
        ('Avg score of top 50', f"{top50['Percentage'].mean():.2f}%"),
        ('Avg attendance of top 50', f"{top50['Attendance'].mean():.2f}%"),
        ('Grades A+ in top 50', str(int((top50['Grade']=='A+').sum()))),
    ]:
        ws.cell(r, 1, label).font = _font(size=9, bold=True)
        ws.cell(r, 2, val).font   = _font(size=9)
        ws.merge_cells(f'B{r}:D{r}')
        r += 1

# ─────────────────────────────────────────────────────────────────────────────
# Report 2: At-Risk / Weak Students
# ─────────────────────────────────────────────────────────────────────────────
def report_weak_students(df, wb):
    ws = wb.create_sheet('Weak_Students')
    ws.sheet_view.showGridLines = False
    _report_title(ws, '⚠️  STUDENTS NEEDING INTERVENTION', 'Score < 45% OR Attendance < 75%')
    _meta_row(ws, 3)

    risk_df = df[(df['Percentage'] < 45) | (df['Attendance'] < 75)].copy()
    risk_df = risk_df.sort_values(['Risk_Category','Percentage'])

    # Risk summary
    for ri, (cat, cnt) in enumerate(risk_df['Risk_Category'].value_counts().items()):
        ws.cell(5, ri*3+1, cat).font  = _font(10, bold=True, color='CF222E')
        ws.cell(5, ri*3+2, cnt).font  = _font(10)
        ws.merge_cells(start_row=5, start_column=ri*3+2, end_row=5, end_column=ri*3+3)

    headers = ['Roll No','Name','Class','Section','Maths','Science','English',
               'SST','Computer','Score %','Attendance','Grade','Risk Level','Weak Subjects']
    widths  = [9, 22, 7, 8, 8, 9, 9, 7, 10, 9, 12, 7, 12, 30]
    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        _hdr_cell(ws, 7, ci, h, bg='9A3324', width=w)

    def find_weak(row):
        weak = [s for s in SUBJECTS if row[s] < 40]
        return ', '.join(weak) if weak else 'Borderline'

    for ri, (_, row) in enumerate(risk_df.iterrows(), 8):
        bg = 'FFF5F5' if row['Risk_Category'] in ['Critical','High Risk'] else 'FFFBF0'
        weak_subj = find_weak(row)
        vals = [row['Roll_No'], row['Name'], f"Cl {int(row['Class'])}", row['Section'],
                row['Maths'], row['Science'], row['English'], row['SST'], row['Computer'],
                f"{row['Percentage']:.1f}%", f"{row['Attendance']:.1f}%",
                row['Grade'], row['Risk_Category'], weak_subj]
        risk_color = 'CF222E' if row['Risk_Category'] == 'Critical' else \
                     'D1242F' if row['Risk_Category'] == 'High Risk' else '9A6700'
        for ci, v in enumerate(vals, 1):
            col = risk_color if ci in [12, 13] else '000000'
            _data_cell(ws, ri, ci, v, bg=bg, color=col,
                      bold=(ci == 13), align_h='center' if ci not in [2, 14] else 'left')

# ─────────────────────────────────────────────────────────────────────────────
# Report 3: Attendance Defaulters
# ─────────────────────────────────────────────────────────────────────────────
def report_attendance(df, wb):
    ws = wb.create_sheet('Attendance_Defaulters')
    ws.sheet_view.showGridLines = False

    thresholds = [
        ('Critical (<70%)',    df[df['Attendance'] < 70],   'CF222E', 'FFF0EE'),
        ('Warning (70-75%)',   df[(df['Attendance']>=70) & (df['Attendance']<75)], '9A6700', 'FFFBF0'),
        ('Monitor (75-80%)',   df[(df['Attendance']>=75) & (df['Attendance']<80)], '1A7F37', 'F0FFF5'),
    ]

    _report_title(ws, '  ATTENDANCE DEFAULTERS REPORT', 'Students with Attendance below 80%')
    _meta_row(ws, 3)

    # Stats bar
    total_def = sum(len(t[1]) for t in thresholds)
    ws.cell(5, 1, f'Total Defaulters: {total_def}').font = _font(11, bold=True, color='CF222E')
    ws.merge_cells('A5:D5')
    for i, (label, grp, color, _) in enumerate(thresholds, 1):
        ws.cell(5, i*3+2, f'{label}: {len(grp)}').font = _font(9, bold=True, color=color)
        ws.merge_cells(start_row=5, start_column=i*3+2, end_row=5, end_column=i*3+4)

    r = 7
    for label, grp, color, bg_section in thresholds:
        if grp.empty: continue
        ws.merge_cells(f'A{r}:L{r}')
        sec = ws.cell(r, 1, f'  {label}  —  {len(grp)} students')
        sec.font = _font(10, bold=True, color='FFFFFF')
        sec.fill = _fill(color)
        sec.alignment = _align('left', 'center')
        r += 1
        headers = ['Roll No','Name','Class','Section','Attendance %','Score %',
                   'Grade','Maths','Science','English','SST','Computer']
        widths  = [9, 22, 7, 8, 13, 9, 7, 8, 9, 9, 7, 10]
        for ci, (h, w) in enumerate(zip(headers, widths), 1):
            _hdr_cell(ws, r, ci, h, bg='444444', width=w)
        r += 1
        grp_sorted = grp.sort_values('Attendance')
        for _, row in grp_sorted.iterrows():
            bg = bg_section if _ % 2 == 0 else 'FFFFFF'
            vals = [row['Roll_No'], row['Name'], f"Cl {int(row['Class'])}", row['Section'],
                    f"{row['Attendance']:.1f}%", f"{row['Percentage']:.1f}%",
                    row['Grade'], row['Maths'], row['Science'], row['English'],
                    row['SST'], row['Computer']]
            for ci, v in enumerate(vals, 1):
                att_color = color if ci == 5 else '000000'
                _data_cell(ws, r, ci, v, bg=bg, color=att_color, bold=(ci == 5),
                          align_h='center' if ci not in [2] else 'left')
            r += 1
        r += 1

# ─────────────────────────────────────────────────────────────────────────────
# Report 4: Class-wise Performance Report
# ─────────────────────────────────────────────────────────────────────────────
def report_classwise(df, wb):
    ws = wb.create_sheet('Class_Performance')
    ws.sheet_view.showGridLines = False
    _report_title(ws, '📊  CLASS-WISE PERFORMANCE REPORT', 'Academic analysis by class and section')
    _meta_row(ws, 3)

    r = 5
    for cls in sorted(df['Class'].unique()):
        cls_df = df[df['Class'] == cls]
        # Class header
        ws.merge_cells(f'A{r}:N{r}')
        ch = ws.cell(r, 1, f'  CLASS {cls}  —  {len(cls_df)} Students')
        ch.font = _font(11, bold=True, color='FFFFFF')
        ch.fill = _fill('2E75B6')
        ch.alignment = _align('left', 'center')
        r += 1

        # Class KPI row
        kpi_vals = [
            ('Avg Score', f"{cls_df['Percentage'].mean():.1f}%"),
            ('Pass Rate', f"{(cls_df['Remarks']=='Pass').mean()*100:.1f}%"),
            ('Highest',   f"{cls_df['Percentage'].max():.1f}%"),
            ('Avg Attend', f"{cls_df['Attendance'].mean():.1f}%"),
        ]
        for ki, (klab, kval) in enumerate(kpi_vals):
            ws.cell(r, ki*3+1, klab).font = _font(9, bold=True, color='2E75B6')
            ws.cell(r, ki*3+2, kval).font = _font(9, bold=True)
            ws.merge_cells(start_row=r, start_column=ki*3+2, end_row=r, end_column=ki*3+3)
        r += 1

        # Section breakdown
        headers = ['Section','Students','Avg %','Pass %','Highest','Lowest',
                   'Avg Maths','Avg Sci','Avg Eng','Avg SST','Avg Comp']
        for ci, h in enumerate(headers, 1):
            _hdr_cell(ws, r, ci, h, bg='4472C4')
        r += 1
        for sec in sorted(cls_df['Section'].unique()):
            sec_df = cls_df[cls_df['Section'] == sec]
            bg = 'EBF3FB' if sec in ['A','C'] else 'FFFFFF'
            vals = [sec, len(sec_df),
                    f"{sec_df['Percentage'].mean():.1f}%",
                    f"{(sec_df['Remarks']=='Pass').mean()*100:.1f}%",
                    f"{sec_df['Percentage'].max():.1f}%",
                    f"{sec_df['Percentage'].min():.1f}%"] + \
                   [f"{sec_df[s].mean():.1f}" for s in SUBJECTS]
            for ci, v in enumerate(vals, 1):
                _data_cell(ws, r, ci, v, bg=bg, align_h='center')
            r += 1

        # Class topper
        topper = cls_df.nlargest(1, 'Percentage').iloc[0]
        ws.cell(r, 1, f"🏆 Class Topper: {topper['Name']} (Roll {int(topper['Roll_No'])}) — {topper['Percentage']:.1f}%")
        ws.cell(r, 1).font = _font(9, bold=True, color='B8860B')
        ws.merge_cells(f'A{r}:N{r}')
        r += 2

    for i in range(1, 15):
        if ws.column_dimensions[get_column_letter(i)].width < 8:
            ws.column_dimensions[get_column_letter(i)].width = 10
    ws.column_dimensions['B'].width = 24

# ─────────────────────────────────────────────────────────────────────────────
# Report 5: Individual Student Report Card (sample top 30)
# ─────────────────────────────────────────────────────────────────────────────
def report_student_cards(df, wb):
    ws = wb.create_sheet('Student_Report_Cards')
    ws.sheet_view.showGridLines = False

    sample = pd.concat([
        df.nlargest(10, 'Percentage'),
        df.nsmallest(10, 'Percentage'),
        df[df['Attendance'] < 75].head(10)
    ]).drop_duplicates(subset='Roll_No').head(30)

    r = 1
    for _, row in sample.iterrows():
        # Card border
        ws.merge_cells(f'A{r}:H{r}')
        hdr = ws.cell(r, 1, f"STUDENT REPORT CARD  |  Academic Year 2024-25")
        hdr.font = _font(11, bold=True, color='FFFFFF')
        hdr.fill = _fill('1F4E79')
        hdr.alignment = _align('center', 'center')
        ws.row_dimensions[r].height = 22
        r += 1

        # Student basic info
        info_pairs = [
            ('Roll No',   row['Roll_No'],    'Name',       row['Name']),
            ('Class',     f"Class {int(row['Class'])} - Section {row['Section']}", 'Gender', row['Gender']),
            ('City',      row.get('City','N/A'), 'Grade', row['Grade']),
        ]
        for l1, v1, l2, v2 in info_pairs:
            ws.cell(r, 1, l1).font = _font(9, bold=True, color='2E75B6')
            ws.cell(r, 2, v1).font = _font(9)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
            ws.cell(r, 5, l2).font = _font(9, bold=True, color='2E75B6')
            ws.cell(r, 6, v2).font = _font(9)
            ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
            r += 1

        # Marks table
        ws.cell(r, 1, 'ACADEMIC PERFORMANCE').font = _font(10, bold=True, color='1F4E79')
        ws.merge_cells(f'A{r}:H{r}')
        r += 1

        for ci, h in enumerate(['Subject','Marks Obtained','Max Marks','%','Grade'], 1):
            _hdr_cell(ws, r, ci, h, bg='4472C4')
        r += 1

        subj_max = 100
        for subj in SUBJECTS:
            marks = row[subj]
            pct = marks / subj_max * 100
            g = 'A+' if pct>=90 else 'A' if pct>=75 else 'B' if pct>=60 else 'C' if pct>=45 else 'D' if pct>=33 else 'F'
            bg = 'F0FFF5' if pct >= 60 else 'FFF5F5' if pct < 40 else 'FFFBF0'
            for ci, v in enumerate([subj, marks, subj_max, f'{pct:.1f}%', g], 1):
                _data_cell(ws, r, ci, v, bg=bg, align_h='center')
            r += 1

        # Total row
        total = row['Total']
        pct   = row['Percentage']
        for ci, v in enumerate(['TOTAL', total, 500, f'{pct:.1f}%', row['Grade']], 1):
            c = ws.cell(r, ci, v)
            c.font = _font(10, bold=True)
            c.fill = _fill('DEEAF1')
            c.alignment = _align('center')
            c.border = _border()
        r += 1

        # Attendance & remarks
        att_color = 'CF222E' if row['Attendance'] < 75 else '1A7F37'
        ws.cell(r, 1, 'Attendance').font = _font(9, bold=True, color='2E75B6')
        ws.cell(r, 2, f"{row['Attendance']:.1f}%").font = _font(9, bold=True, color=att_color)
        ws.cell(r, 4, 'Band').font = _font(9, bold=True, color='2E75B6')
        ws.cell(r, 5, row['Performance_Band']).font = _font(9, bold=True)
        ws.cell(r, 7, 'Result').font = _font(9, bold=True, color='2E75B6')
        ws.cell(r, 8, row['Remarks']).font = _font(9, bold=True,
            color='1A7F37' if row['Remarks']=='Pass' else 'CF222E')
        r += 1

        # Separator
        ws.merge_cells(f'A{r}:H{r}')
        ws.cell(r, 1).fill = _fill('CCCCCC')
        ws.row_dimensions[r].height = 4
        r += 2

    for i in range(1, 9):
        ws.column_dimensions[get_column_letter(i)].width = 18

# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────
def generate_all_reports():
    df = pd.read_csv(os.path.join(DATA_DIR, 'predictions.csv'))

    wb = Workbook()
    wb.remove(wb.active)

    print("  Generating Topper Report...")
    report_toppers(df, wb)

    print("  Generating Weak Students Report...")
    report_weak_students(df, wb)

    print("  Generating Attendance Defaulters Report...")
    report_attendance(df, wb)

    print("  Generating Class-wise Performance Report...")
    report_classwise(df, wb)

    print("  Generating Student Report Cards...")
    report_student_cards(df, wb)

    out = os.path.join(REP_DIR, 'Student_Performance_Reports.xlsx')
    wb.save(out)
    print(f"\n   All reports saved: {out}")
    return out

if __name__ == '__main__':
    generate_all_reports()
