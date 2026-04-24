"""
Excel Dashboard
Student_Performance_Dashboard.xlsx
Sheets: Raw_Data, Cleaned_Data, Summary, Dashboard_Dark, Dashboard_Light, Reports, Prediction
"""

import os, sys
sys.path.insert(0, os.path.dirname(__file__))

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE = os.path.join(os.path.dirname(__file__), '..')
DATA_DIR  = os.path.join(BASE, 'data')
DASH_DIR  = os.path.join(BASE, 'dashboard')

SUBJECTS = ['Maths', 'Science', 'English', 'SST', 'Computer']

# ── Color palettes ─────────────────────────────────────────────────────────────
DARK  = dict(bg='0D1117', card='161B22', accent='58A6FF', green='3FB950',
             red='F78166', yellow='FFA657', text='E6EDF3', sub='8B949E',
             border='30363D', purple='D2A8FF')
LIGHT = dict(bg='F6F8FA', card='FFFFFF', accent='0969DA', green='1A7F37',
             red='CF222E', yellow='9A6700', text='1F2328', sub='656D76',
             border='D1D9E0', purple='8250DF')

def border(color='D0D7DE', style='thin'):
    s = Side(border_style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def fill(hex_color):
    return PatternFill('solid', fgColor=hex_color)

def font(name='Calibri', size=11, bold=False, color='000000', italic=False):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)

def align(h='left', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def set_col_width(ws, col_letter, width):
    ws.column_dimensions[col_letter].width = width

def freeze(ws, cell):
    ws.freeze_panes = cell

# ── Raw / Cleaned data sheets ───────────────────────────────────────────────────

def write_data_sheet(wb, name, df):
    ws = wb.create_sheet(name)
    # Header row
    for ci, col in enumerate(df.columns, 1):
        c = ws.cell(1, ci, col)
        c.font  = font('Calibri', 11, True, 'FFFFFF')
        c.fill  = fill('1F4E79')
        c.alignment = align('center')
        c.border = border('FFFFFF')
    # Data
    for ri, row in enumerate(df.itertuples(index=False), 2):
        bg = 'F2F7FF' if ri % 2 == 0 else 'FFFFFF'
        for ci, val in enumerate(row, 1):
            c = ws.cell(ri, ci, val)
            c.fill = fill(bg)
            c.font = font('Calibri', 10)
            c.alignment = align('center' if isinstance(val, (int, float)) else 'left')
    # Auto width
    for ci, col in enumerate(df.columns, 1):
        max_w = max(len(str(col)), df[col].astype(str).str.len().max())
        ws.column_dimensions[get_column_letter(ci)].width = min(max_w + 3, 28)
    freeze(ws, 'A2')
    # Table style
    try:
        ref = f"A1:{get_column_letter(len(df.columns))}{len(df)+1}"
        tbl = Table(displayName=name.replace(' ', '_'), ref=ref)
        tbl.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        ws.add_table(tbl)
    except Exception:
        pass
    return ws

# ── Summary sheet ───────────────────────────────────────────────────────────────

def write_summary(wb, df):
    ws = wb.create_sheet('Summary')
    ws.sheet_view.showGridLines = False

    def title_row(row, txt, bg='1F4E79'):
        c = ws.cell(row, 1, txt)
        c.font = font('Calibri', 13, True, 'FFFFFF')
        c.fill = fill(bg)
        c.alignment = align('center')
        ws.merge_cells(f'A{row}:F{row}')

    def kpi(row, label, value, note=''):
        ws.cell(row, 1, label).font = font('Calibri', 10, True)
        ws.cell(row, 2, value).font = font('Calibri', 10)
        ws.cell(row, 3, note).font  = font('Calibri', 9, color='666666', italic=True)
        for c in range(1, 4):
            ws.cell(row, c).alignment = align('left' if c == 1 else 'right' if c == 2 else 'left')

    r = 1
    title_row(r, '  STUDENT PERFORMANCE ANALYSIS — EXECUTIVE SUMMARY'); r += 2

    title_row(r, 'OVERVIEW KPIs', '2E75B6'); r += 1
    total = len(df)
    passed = (df['Remarks'] == 'Pass').sum()
    kpi(r, 'Total Students', total); r += 1
    kpi(r, 'Pass Count', int(passed)); r += 1
    kpi(r, 'Fail Count', int(total - passed)); r += 1
    kpi(r, 'Pass Rate', f'{passed/total*100:.1f}%'); r += 1
    kpi(r, 'Average Score', f'{df["Percentage"].mean():.2f}%'); r += 1
    kpi(r, 'Average Attendance', f'{df["Attendance"].mean():.2f}%'); r += 1
    kpi(r, 'Highest Score', f'{df["Percentage"].max():.1f}%'); r += 1
    kpi(r, 'Lowest Score',  f'{df["Percentage"].min():.1f}%'); r += 2

    title_row(r, 'SUBJECT AVERAGES', '2E75B6'); r += 1
    for subj in SUBJECTS:
        kpi(r, subj, f'{df[subj].mean():.1f}'); r += 1
    r += 1

    title_row(r, 'GENDER BREAKDOWN', '2E75B6'); r += 1
    for g, grp in df.groupby('Gender'):
        kpi(r, g, f'{grp["Percentage"].mean():.2f}%', f'n={len(grp)}'); r += 1
    r += 1

    title_row(r, 'GRADE DISTRIBUTION', '2E75B6'); r += 1
    for g in ['A+','A','B','C','D','F']:
        cnt = (df['Grade'] == g).sum()
        kpi(r, f'Grade {g}', cnt, f'{cnt/total*100:.1f}%'); r += 1
    r += 1

    title_row(r, 'PERFORMANCE BANDS', '2E75B6'); r += 1
    for band in ['Outstanding','Excellent','Good','Average','Below Average','At Risk']:
        cnt = (df['Performance_Band'] == band).sum()
        kpi(r, band, cnt, f'{cnt/total*100:.1f}%'); r += 1

    for col in ['A','B','C','D','E','F']:
        ws.column_dimensions[col].width = 28 if col == 'A' else 18

    return ws

# ── Dashboard Dark ───────────────────────────────────────────────────────────────

def write_dashboard_dark(wb, df):
    ws = wb.create_sheet('Dashboard_Dark')
    ws.sheet_view.showGridLines = False
    P = DARK

    def h(hex_str): return hex_str.lstrip('#')

    # Background
    for row in ws.iter_rows(min_row=1, max_row=80, min_col=1, max_col=30):
        for cell in row:
            cell.fill = fill(h(P['bg']))

    # ── Title Banner ──────────────────────────────────────────────
    ws.merge_cells('B2:Y3')
    tc = ws['B2']
    tc.value = '🎓  STUDENT PERFORMANCE ANALYTICS  |  DARK DASHBOARD'
    tc.font  = font('Calibri', 18, True, h(P['text']))
    tc.fill  = fill(h(P['card']))
    tc.alignment = align('center', 'center')
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22

    # ── KPI Cards ────────────────────────────────────────────────
    total   = len(df)
    passed  = int((df['Remarks'] == 'Pass').sum())
    avg_pct = df['Percentage'].mean()
    avg_att = df['Attendance'].mean()
    high    = df['Percentage'].max()

    kpi_data = [
        ('TOTAL STUDENTS', total,           P['accent']),
        ('PASS RATE',      f'{passed/total*100:.1f}%', P['green']),
        ('AVG SCORE',      f'{avg_pct:.1f}%', P['yellow']),
        ('AVG ATTENDANCE', f'{avg_att:.1f}%', P['purple']),
        ('HIGHEST SCORE',  f'{high:.1f}%',    P['red']),
    ]

    kpi_cols = [2, 7, 12, 17, 22]
    for (label, val, accent), col in zip(kpi_data, kpi_cols):
        # Card bg
        for r in range(5, 9):
            for c in range(col, col+4):
                ws.cell(r, c).fill = fill(h(P['card']))
        # Top accent bar
        for c in range(col, col+4):
            ws.cell(5, c).fill = fill(h(accent))
        ws.row_dimensions[5].height = 5
        # Label
        ws.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col+3)
        lc = ws.cell(6, col, label)
        lc.font = font('Calibri', 9, True, h(P['sub']))
        lc.fill = fill(h(P['card']))
        lc.alignment = align('center')
        # Value
        ws.merge_cells(start_row=7, start_column=col, end_row=8, end_column=col+3)
        vc = ws.cell(7, col, str(val))
        vc.font = font('Calibri', 20, True, h(accent))
        vc.fill = fill(h(P['card']))
        vc.alignment = align('center', 'center')

    ws.row_dimensions[6].height = 14
    ws.row_dimensions[7].height = 28
    ws.row_dimensions[8].height = 12

    # ── Subject Avg Chart ─────────────────────────────────────────
    subj_avgs = df[SUBJECTS].mean().round(2)
    srow = 10
    ws.cell(srow, 2, 'Subject').font = font('Calibri', 9, True, h(P['sub']))
    ws.cell(srow, 3, 'Average').font = font('Calibri', 9, True, h(P['sub']))
    for i, (s, v) in enumerate(subj_avgs.items(), srow+1):
        ws.cell(i, 2, s).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, 3, v).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, 2).fill = ws.cell(i, 3).fill = fill(h(P['card']))

    chart1 = BarChart()
    chart1.type = 'col'
    chart1.title = 'Subject-wise Average Marks'
    chart1.y_axis.title = 'Average Marks'
    chart1.style = 10
    chart1.width = 14; chart1.height = 9
    chart1.grouping = 'clustered'
    data_ref = Reference(ws, min_col=3, min_row=srow, max_row=srow+5)
    cats_ref = Reference(ws, min_col=2, min_row=srow+1, max_row=srow+5)
    chart1.add_data(data_ref, titles_from_data=True)
    chart1.set_categories(cats_ref)
    chart1.series[0].graphicalProperties.solidFill = h(P['accent'])
    ws.add_chart(chart1, 'B10')

    # ── Gender Performance ─────────────────────────────────────────
    grow = 10
    gcol = 14
    gdata = df.groupby('Gender')['Percentage'].mean().round(2)
    ws.cell(grow,   gcol, 'Gender').font = font('Calibri', 9, True, h(P['sub']))
    ws.cell(grow,   gcol+1, 'Avg %').font = font('Calibri', 9, True, h(P['sub']))
    ws.cell(grow,   gcol+2, 'Count').font = font('Calibri', 9, True, h(P['sub']))
    for i, (g, v) in enumerate(gdata.items(), grow+1):
        ws.cell(i, gcol,   g).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, gcol+1, v).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, gcol+2, int(df[df['Gender']==g].shape[0])).font = font('Calibri', 9, color=h(P['text']))
        for cc in range(gcol, gcol+3):
            ws.cell(i, cc).fill = fill(h(P['card']))

    chart2 = PieChart()
    chart2.title = 'Gender Distribution'
    chart2.style = 10
    chart2.width = 11; chart2.height = 9
    pdata = Reference(ws, min_col=gcol+1, min_row=grow, max_row=grow+2)
    pcats = Reference(ws, min_col=gcol,   min_row=grow+1, max_row=grow+2)
    chart2.add_data(pdata, titles_from_data=True)
    chart2.set_categories(pcats)
    ws.add_chart(chart2, f'{get_column_letter(gcol)}10')

    # ── Class Performance Table ────────────────────────────────────
    class_stats = df.groupby('Class')['Percentage'].agg(['mean','count','min','max']).round(2)
    crow = 24; ccol = 2
    headers = ['Class','Avg %','Students','Min','Max']
    for ci, h_ in enumerate(headers):
        c = ws.cell(crow, ccol+ci, h_)
        c.font = font('Calibri', 9, True, h(P['text']))
        c.fill = fill(h(P['accent']))
        c.alignment = align('center')
    for ri, (cls, row) in enumerate(class_stats.iterrows(), crow+1):
        bg = h(P['card']) if ri % 2 == 0 else h(P['bg'])
        vals = [f'Class {int(cls)}', f'{row["mean"]:.1f}%', int(row['count']),
                f'{row["min"]:.1f}%', f'{row["max"]:.1f}%']
        for ci, v in enumerate(vals):
            cell = ws.cell(ri, ccol+ci, v)
            cell.fill = fill(bg)
            cell.font = font('Calibri', 9, color=h(P['text']))
            cell.alignment = align('center')

    # ── Top 10 Leaderboard ─────────────────────────────────────────
    top10 = df.nlargest(10, 'Percentage')[['Roll_No','Name','Class','Percentage','Attendance','Grade']]
    lrow = 24; lcol = 9
    ws.merge_cells(start_row=lrow, start_column=lcol, end_row=lrow, end_column=lcol+5)
    lhdr = ws.cell(lrow, lcol, '  TOP 10 LEADERBOARD')
    lhdr.font = font('Calibri', 11, True, h(P['yellow']))
    lhdr.fill = fill(h(P['card']))
    lhdr.alignment = align('center')
    lrow += 1
    for ci, hdr in enumerate(['Roll No','Name','Class','Score %','Attendance','Grade']):
        c = ws.cell(lrow, lcol+ci, hdr)
        c.font = font('Calibri', 9, True, h(P['text']))
        c.fill = fill(h(P['accent']))
        c.alignment = align('center')
    for ri, (_, row) in enumerate(top10.iterrows(), lrow+1):
        medal = '🥇' if ri == lrow+1 else '🥈' if ri == lrow+2 else '🥉' if ri == lrow+3 else f'#{ri-lrow}'
        bg = h(P['card'])
        vals = [row['Roll_No'], row['Name'], f'Cl {row["Class"]}',
                f'{row["Percentage"]:.1f}%', f'{row["Attendance"]:.1f}%', row['Grade']]
        for ci, v in enumerate(vals):
            cell = ws.cell(ri, lcol+ci, v)
            cell.fill = fill(bg)
            cell.font = font('Calibri', 9, color=(h(P['yellow']) if ci == 3 else h(P['text'])),
                             bold=(ci == 3))
            cell.alignment = align('center')

    # ── Grade Distribution Bar ─────────────────────────────────────
    grade_order = ['A+','A','B','C','D','F']
    grow2 = 38; gcol2 = 2
    ws.cell(grow2, gcol2, 'Grade').font = font('Calibri', 9, True, h(P['sub']))
    ws.cell(grow2, gcol2+1, 'Count').font = font('Calibri', 9, True, h(P['sub']))
    for i, g in enumerate(grade_order, grow2+1):
        cnt = int((df['Grade'] == g).sum())
        ws.cell(i, gcol2, g).fill = fill(h(P['card']))
        ws.cell(i, gcol2+1, cnt).fill = fill(h(P['card']))
        ws.cell(i, gcol2).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, gcol2+1).font = font('Calibri', 9, color=h(P['text']))

    chart3 = BarChart()
    chart3.type = 'col'
    chart3.title = 'Grade Distribution'
    chart3.style = 10
    chart3.width = 14; chart3.height = 9
    d3 = Reference(ws, min_col=gcol2+1, min_row=grow2, max_row=grow2+6)
    c3 = Reference(ws, min_col=gcol2,   min_row=grow2+1, max_row=grow2+6)
    chart3.add_data(d3, titles_from_data=True)
    chart3.set_categories(c3)
    chart3.series[0].graphicalProperties.solidFill = h(P['green'])
    ws.add_chart(chart3, f'B38')

    # ── Attendance Distribution ────────────────────────────────────
    att_bins = ['<70','70-75','75-80','80-85','85-90','90-95','95+']
    att_cuts = pd.cut(df['Attendance'], bins=[0,70,75,80,85,90,95,100],
                     labels=att_bins, right=False)
    att_counts = att_cuts.value_counts().reindex(att_bins, fill_value=0)
    arow = 38; acol = 14
    ws.cell(arow, acol, 'Att Range').font = font('Calibri', 9, True, h(P['sub']))
    ws.cell(arow, acol+1, 'Students').font = font('Calibri', 9, True, h(P['sub']))
    for i, (rng, cnt) in enumerate(att_counts.items(), arow+1):
        ws.cell(i, acol, rng).fill = fill(h(P['card']))
        ws.cell(i, acol+1, int(cnt)).fill = fill(h(P['card']))
        ws.cell(i, acol).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, acol+1).font = font('Calibri', 9, color=h(P['text']))

    chart4 = BarChart()
    chart4.type = 'col'
    chart4.title = 'Attendance Distribution'
    chart4.style = 10
    chart4.width = 12; chart4.height = 9
    d4 = Reference(ws, min_col=acol+1, min_row=arow, max_row=arow+7)
    c4 = Reference(ws, min_col=acol,   min_row=arow+1, max_row=arow+7)
    chart4.add_data(d4, titles_from_data=True)
    chart4.set_categories(c4)
    chart4.series[0].graphicalProperties.solidFill = h(P['purple'])
    ws.add_chart(chart4, f'{get_column_letter(acol)}38')

    # Column widths
    for i in range(1, 30):
        ws.column_dimensions[get_column_letter(i)].width = 10
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['J'].width = 20
    ws.column_dimensions['O'].width = 18

    return ws

# ── Dashboard Light ──────────────────────────────────────────────────────────────

def write_dashboard_light(wb, df):
    ws = wb.create_sheet('Dashboard_Light')
    ws.sheet_view.showGridLines = False
    P = LIGHT

    def h(hex_str): return hex_str.lstrip('#')

    # Title
    ws.merge_cells('B2:Y3')
    tc = ws['B2']
    tc.value = '🎓  STUDENT PERFORMANCE ANALYTICS  |  LIGHT DASHBOARD'
    tc.font  = font('Calibri', 18, True, h(P['text']))
    tc.fill  = fill('EBF3FB')
    tc.alignment = align('center', 'center')
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22

    total   = len(df)
    passed  = int((df['Remarks'] == 'Pass').sum())
    avg_pct = df['Percentage'].mean()
    avg_att = df['Attendance'].mean()
    high    = df['Percentage'].max()

    kpi_data = [
        ('TOTAL STUDENTS', total,           P['accent'], 'BDE0FF'),
        ('PASS RATE',      f'{passed/total*100:.1f}%', P['green'],  'CCFCD6'),
        ('AVG SCORE',      f'{avg_pct:.1f}%', P['yellow'], 'FFF0C4'),
        ('AVG ATTENDANCE', f'{avg_att:.1f}%', P['purple'], 'EDE6FF'),
        ('HIGHEST SCORE',  f'{high:.1f}%',    P['red'],   'FFDDD8'),
    ]

    kpi_cols = [2, 7, 12, 17, 22]
    for (label, val, accent, card_bg), col in zip(kpi_data, kpi_cols):
        for r in range(5, 9):
            for c in range(col, col+4):
                ws.cell(r, c).fill = fill(card_bg)
                ws.cell(r, c).border = border(h(P['border']))
        for c in range(col, col+4):
            ws.cell(5, c).fill = fill(h(accent))
        ws.row_dimensions[5].height = 5
        ws.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col+3)
        lc = ws.cell(6, col, label)
        lc.font = font('Calibri', 9, True, h(P['sub']))
        lc.fill = fill(card_bg)
        lc.alignment = align('center')
        ws.merge_cells(start_row=7, start_column=col, end_row=8, end_column=col+3)
        vc = ws.cell(7, col, str(val))
        vc.font = font('Calibri', 20, True, h(accent))
        vc.fill = fill(card_bg)
        vc.alignment = align('center', 'center')

    ws.row_dimensions[6].height = 14
    ws.row_dimensions[7].height = 28
    ws.row_dimensions[8].height = 12

    # Subject avg bar chart (reuse data from dark sheet in Cleaned_Data)
    subj_avgs = df[SUBJECTS].mean().round(2)
    srow = 10
    ws.cell(srow, 2, 'Subject').font = font('Calibri', 9, True, 'FFFFFF')
    ws.cell(srow, 2).fill = fill(h(P['accent']))
    ws.cell(srow, 3, 'Average').font = font('Calibri', 9, True, 'FFFFFF')
    ws.cell(srow, 3).fill = fill(h(P['accent']))
    for i, (s, v) in enumerate(subj_avgs.items(), srow+1):
        ws.cell(i, 2, s)
        ws.cell(i, 3, v)
        ws.cell(i, 2).fill = fill('F0F6FF' if i % 2 == 0 else 'FFFFFF')
        ws.cell(i, 3).fill = fill('F0F6FF' if i % 2 == 0 else 'FFFFFF')
        ws.cell(i, 2).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, 3).font = font('Calibri', 9, color=h(P['text']))

    chart1 = BarChart()
    chart1.type = 'col'
    chart1.title = 'Subject-wise Average Marks'
    chart1.style = 2
    chart1.width = 14; chart1.height = 9
    d1 = Reference(ws, min_col=3, min_row=srow, max_row=srow+5)
    c1 = Reference(ws, min_col=2, min_row=srow+1, max_row=srow+5)
    chart1.add_data(d1, titles_from_data=True)
    chart1.set_categories(c1)
    chart1.series[0].graphicalProperties.solidFill = h(P['accent'])
    ws.add_chart(chart1, 'B10')

    # Gender pie chart
    gdata = df['Gender'].value_counts()
    grow = 10; gcol = 14
    ws.cell(grow,   gcol, 'Gender')
    ws.cell(grow,   gcol+1, 'Count')
    ws.cell(grow, gcol).fill = ws.cell(grow, gcol+1).fill = fill(h(P['accent']))
    ws.cell(grow, gcol).font = ws.cell(grow, gcol+1).font = font('Calibri', 9, True, 'FFFFFF')
    for i, (g, cnt) in enumerate(gdata.items(), grow+1):
        ws.cell(i, gcol, g)
        ws.cell(i, gcol+1, int(cnt))
        bg = 'F0F6FF' if i % 2 == 0 else 'FFFFFF'
        ws.cell(i, gcol).fill = ws.cell(i, gcol+1).fill = fill(bg)
        ws.cell(i, gcol).font = ws.cell(i, gcol+1).font = font('Calibri', 9, color=h(P['text']))

    chart2 = PieChart()
    chart2.title = 'Gender Distribution'
    chart2.style = 2
    chart2.width = 11; chart2.height = 9
    pdata = Reference(ws, min_col=gcol+1, min_row=grow, max_row=grow+2)
    pcats = Reference(ws, min_col=gcol,   min_row=grow+1, max_row=grow+2)
    chart2.add_data(pdata, titles_from_data=True)
    chart2.set_categories(pcats)
    ws.add_chart(chart2, f'{get_column_letter(gcol)}10')

    # Performance band horizontal bar
    band_order = ['Outstanding','Excellent','Good','Average','Below Average','At Risk']
    brow = 24; bcol = 2
    ws.merge_cells(start_row=brow, start_column=bcol, end_row=brow, end_column=bcol+3)
    bhdr = ws.cell(brow, bcol, 'Performance Band Breakdown')
    bhdr.font = font('Calibri', 11, True, h(P['text']))
    bhdr.alignment = align('center')
    brow += 1
    ws.cell(brow, bcol, 'Band').fill = fill(h(P['accent']))
    ws.cell(brow, bcol, 'Band').font = font('Calibri', 9, True, 'FFFFFF')
    ws.cell(brow, bcol+1, 'Count').fill = fill(h(P['accent']))
    ws.cell(brow, bcol+1, 'Count').font = font('Calibri', 9, True, 'FFFFFF')
    ws.cell(brow, bcol+2, '%').fill = fill(h(P['accent']))
    ws.cell(brow, bcol+2, '%').font = font('Calibri', 9, True, 'FFFFFF')
    for i, band in enumerate(band_order, brow+1):
        cnt = int((df['Performance_Band'] == band).sum())
        bg = 'F0F6FF' if i % 2 == 0 else 'FFFFFF'
        ws.cell(i, bcol,   band).fill   = fill(bg)
        ws.cell(i, bcol+1, cnt).fill    = fill(bg)
        ws.cell(i, bcol+2, f'{cnt/total*100:.1f}%').fill = fill(bg)
        ws.cell(i, bcol).font   = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, bcol+1).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, bcol+2).font = font('Calibri', 9, color=h(P['text']))
        ws.cell(i, bcol).alignment   = align('left')
        ws.cell(i, bcol+1).alignment = align('center')
        ws.cell(i, bcol+2).alignment = align('center')

    # Apply conditional formatting — color scale on Cleaned_Data
    # (will apply there separately)

    for i in range(1, 30):
        ws.column_dimensions[get_column_letter(i)].width = 10
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions[get_column_letter(gcol)].width = 12
    ws.column_dimensions['O'].width = 18
    return ws

# ── Reports sheet ────────────────────────────────────────────────────────────────

def write_reports(wb, df):
    ws = wb.create_sheet('Reports')
    ws.sheet_view.showGridLines = False

    r = 1
    def section_hdr(row, txt):
        ws.merge_cells(f'A{row}:J{row}')
        c = ws.cell(row, 1, txt)
        c.font = font('Calibri', 12, True, 'FFFFFF')
        c.fill = fill('1F4E79')
        c.alignment = align('center')
        return row + 1

    def table_row(row, *vals, bold=False, bg='FFFFFF', colors=None):
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row, ci, v)
            c.font = font('Calibri', 10, bold=bold,
                         color=(colors[ci-1] if colors and ci <= len(colors) else '000000'))
            c.fill = fill(bg)
            c.alignment = align('center' if isinstance(v, (int, float)) else 'left')
        return row + 1

    # 1. Top 20 Toppers
    r = section_hdr(r, '  TOP 20 TOPPERS')
    r = table_row(r, 'Rank','Roll No','Name','Class','Section','Score %',
                  'Attendance','Grade','Band', bold=True, bg='BDE0FF')
    top20 = df.nlargest(20, 'Percentage').reset_index(drop=True)
    for i, (_, row) in enumerate(top20.iterrows(), 1):
        bg = 'F2FFF5' if i % 2 == 0 else 'FFFFFF'
        r = table_row(r, i, row['Roll_No'], row['Name'], row['Class'],
                     row['Section'], f'{row["Percentage"]:.1f}%',
                     f'{row["Attendance"]:.1f}%', row['Grade'],
                     row['Performance_Band'], bg=bg)
    r += 1

    # 2. Bottom 20 / At Risk
    r = section_hdr(r, 'STUDENTS NEEDING INTERVENTION (Bottom 20 + Low Attendance)')
    r = table_row(r, 'Roll No','Name','Class','Section','Score %','Attendance','Grade','Band',
                  bold=True, bg='FFDDD8')
    at_risk = df[(df['Percentage'] < 40) | (df['Attendance'] < 75)].sort_values('Percentage').head(20)
    for _, row in at_risk.iterrows():
        bg = 'FFF5F5' if _ % 2 == 0 else 'FFFFFF'
        r = table_row(r, row['Roll_No'], row['Name'], row['Class'], row['Section'],
                     f'{row["Percentage"]:.1f}%', f'{row["Attendance"]:.1f}%',
                     row['Grade'], row['Performance_Band'],
                     bg=bg, colors=['CC0000','000000','000000','000000',
                                    'CC0000','CC0000','000000','000000'])
    r += 1

    # 3. Attendance Defaulters
    r = section_hdr(r, 'ATTENDANCE DEFAULTERS (< 75%)')
    r = table_row(r, 'Roll No','Name','Class','Section','Attendance %','Score %','Grade',
                  bold=True, bg='FFF0C4')
    defaulters = df[df['Attendance'] < 75].sort_values('Attendance').head(30)
    for _, row in defaulters.iterrows():
        r = table_row(r, row['Roll_No'], row['Name'], row['Class'], row['Section'],
                     f'{row["Attendance"]:.1f}%', f'{row["Percentage"]:.1f}%', row['Grade'])
    r += 1

    # 4. Subject-wise summary
    r = section_hdr(r, ' SUBJECT-WISE PERFORMANCE SUMMARY')
    r = table_row(r, 'Subject','Mean','Median','Std Dev','Min','Max',
                  'Pass Rate (>=33)','Fail Count', bold=True, bg='EDE6FF')
    for subj in SUBJECTS:
        col_data = df[subj]
        pass_rate = f'{(col_data >= 33).mean()*100:.1f}%'
        fail_cnt  = int((col_data < 33).sum())
        r = table_row(r, subj, f'{col_data.mean():.2f}', f'{col_data.median():.1f}',
                     f'{col_data.std():.2f}', f'{col_data.min():.0f}',
                     f'{col_data.max():.0f}', pass_rate, fail_cnt)

    for col in 'ABCDEFGHIJ':
        ws.column_dimensions[col].width = 18
    return ws

# ── Prediction sheet ─────────────────────────────────────────────────────────────

def write_prediction(wb):
    pred_path = os.path.join(DATA_DIR, 'predictions.csv')
    if not os.path.exists(pred_path):
        return
    df = pd.read_csv(pred_path)
    ws = wb.create_sheet('Prediction')
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells('A1:K1')
    tc = ws['A1']
    tc.value = ' ML TOPPER PREDICTION — ENSEMBLE MODEL (LR + Random Forest)'
    tc.font  = font('Calibri', 13, True, 'FFFFFF')
    tc.fill  = fill('1F4E79')
    tc.alignment = align('center')

    display_cols = ['Roll_No','Name','Gender','Class','Section','Percentage',
                    'Attendance','Grade','Topper_Prob_%','Predicted_Topper','Risk_Category']
    header_row = 3
    for ci, col in enumerate(display_cols, 1):
        c = ws.cell(header_row, ci, col)
        c.font = font('Calibri', 9, True, 'FFFFFF')
        c.fill = fill('2E75B6')
        c.alignment = align('center')

    pred_display = df[display_cols].sort_values('Topper_Prob_%', ascending=False).head(200)
    for ri, (_, row) in enumerate(pred_display.iterrows(), header_row+1):
        bg = 'F0FFF5' if row['Predicted_Topper'] == 1 else 'FFF5F5' if row['Risk_Category'] in ['Critical','High Risk'] else 'FFFFFF'
        for ci, col in enumerate(display_cols, 1):
            val = row[col]
            c = ws.cell(ri, ci, val)
            c.fill = fill(bg)
            c.font = font('Calibri', 9)
            c.alignment = align('center')
            if col == 'Topper_Prob_%':
                c.font = font('Calibri', 9, bold=True,
                             color=('1A7F37' if val >= 70 else 'CF222E' if val < 40 else '9A6700'))

    # Model stats note
    r = header_row + len(pred_display) + 3
    notes = [
        ('Model', 'Ensemble (Logistic Regression + Random Forest)'),
        ('Target', 'Top 15% scorers (Percentage ≥ 76%)'),
        ('Features', 'Maths, Science, English, SST, Computer, Attendance'),
        ('AUC (LR)',  '0.9989'),
        ('AUC (RF)', '0.9913'),
        ('Note', 'Green rows = Predicted Toppers | Red rows = High Risk students'),
    ]
    for label, val in notes:
        ws.cell(r, 1, label).font = font('Calibri', 9, True)
        ws.cell(r, 2, val).font   = font('Calibri', 9)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        r += 1

    for i in range(1, 12):
        ws.column_dimensions[get_column_letter(i)].width = 16
    ws.column_dimensions['B'].width = 22
    freeze(ws, 'A4')
    return ws

# ── Main builder ────────────────────────────────────────────────────────────────

def build_dashboard():
    raw_df     = pd.read_csv(os.path.join(DATA_DIR, 'raw_data.csv'))
    cleaned_df = pd.read_csv(os.path.join(DATA_DIR, 'cleaned_data.csv'))

    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    print("  Writing Raw_Data sheet...")
    write_data_sheet(wb, 'Raw_Data', raw_df)

    print("  Writing Cleaned_Data sheet...")
    write_data_sheet(wb, 'Cleaned_Data', cleaned_df)

    # Conditional formatting on Cleaned_Data Percentage column
    cleaned_ws = wb['Cleaned_Data']
    pct_col = cleaned_df.columns.get_loc('Percentage') + 1
    pct_col_letter = get_column_letter(pct_col)
    cleaned_ws.conditional_formatting.add(
        f'{pct_col_letter}2:{pct_col_letter}{len(cleaned_df)+1}',
        ColorScaleRule(start_type='min', start_color='F78166',
                       mid_type='percentile', mid_value=50, mid_color='FFA657',
                       end_type='max', end_color='3FB950'))

    print("  Writing Summary sheet...")
    write_summary(wb, cleaned_df)

    print("  Writing Dashboard_Dark sheet...")
    write_dashboard_dark(wb, cleaned_df)

    print("  Writing Dashboard_Light sheet...")
    write_dashboard_light(wb, cleaned_df)

    print("  Writing Reports sheet...")
    write_reports(wb, cleaned_df)

    print("  Writing Prediction sheet...")
    write_prediction(wb)

    out = os.path.join(DASH_DIR, 'Student_Performance_Dashboard.xlsx')
    wb.save(out)
    print(f"\n  Dashboard saved: {out}")
    return out

if __name__ == '__main__':
    build_dashboard()
