"""
GEDU Grade Centre Comparison Report
=====================================================
Upload two Blackboard Grade Centre snapshots + a collated classlist
to generate a multi-tab comparison report with leaderboards.
"""

import streamlit as st

try:
    import pandas as pd
    import importlib, io, os, re
    from datetime import datetime
    from pathlib import Path
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from student_tracker.parsers import gc_layout
except Exception as e:
    st.error(f"Import error: {e}")
    st.stop()


def _fresh(module):
    """Reload `module` if its file changed since it was loaded (Streamlit Cloud
    keeps imported modules across redeploys - see pages/3_Student_Tracker.py)."""
    stamp = Path(module.__file__).stat().st_mtime
    if getattr(module, "_loaded_mtime", None) != stamp:
        module = importlib.reload(module)
        module._loaded_mtime = stamp
    return module


gc_layout = _fresh(gc_layout)


# -- Styles (deferred to avoid module-level openpyxl issues) -----------------

def get_styles():
    return {
        'FONT_BODY': Font(name='Arial', size=10),
        'FONT_HEADER': Font(name='Arial', size=10, bold=True, color='FFFFFF'),
        'FONT_TITLE': Font(name='Arial', size=14, bold=True),
        'FONT_SUBTITLE': Font(name='Arial', size=11, bold=True, color='333333'),
        'FONT_METRIC': Font(name='Arial', size=20, bold=True),
        'FONT_METRIC_LABEL': Font(name='Arial', size=9, color='666666'),
        'FONT_DELTA_POS': Font(name='Arial', size=10, bold=True, color='1B7A3D'),
        'FONT_DELTA_NEG': Font(name='Arial', size=10, bold=True, color='C0392B'),
        'FONT_DELTA_ZERO': Font(name='Arial', size=10, color='999999'),
        'FILL_HEADER': PatternFill('solid', fgColor='2C3E50'),
        'FILL_STRIPE': PatternFill('solid', fgColor='F8F9FA'),
        'FILL_CARD': PatternFill('solid', fgColor='EBF5FB'),
        'FILL_GOLD': PatternFill('solid', fgColor='FFF9E6'),
        'FILL_SILVER': PatternFill('solid', fgColor='F2F3F4'),
        'FILL_BRONZE': PatternFill('solid', fgColor='FDF2E9'),
        'THIN_BORDER': Border(bottom=Side(style='thin', color='DEE2E6')),
    }

PCT_FMT = '0.0%'


# -- Parsing helpers ---------------------------------------------------------

def parse_gc(uploaded_file):
    content = uploaded_file.read()
    uploaded_file.seek(0)
    for enc in ['utf-16-le', 'utf-16', 'utf-8']:
        try:
            df = pd.read_csv(io.BytesIO(content), encoding=enc, sep='\t', quotechar='"',
                             dtype=str, keep_default_na=False)
            if 'Username' in df.columns:
                df['Username'] = df['Username'].astype(str).str.strip()
                return _one_column_per_assessment(df)
        except Exception:
            continue
    st.error("Could not parse GC file. Check encoding.")
    st.stop()


def extract_date(filename):
    m = re.search(r'(\d{4}-\d{2}-\d{2})-\d{2}-\d{2}-\d{2}', filename)
    if m:
        return datetime.strptime(m.group(1), '%Y-%m-%d')
    return None


def extract_subject(filename):
    m = re.search(r'(GEDU\d+)', filename, re.IGNORECASE)
    return m.group(1).upper() if m else 'UNKNOWN'


GRADEBOOK_COL_RE = re.compile(r'\|\s*\d+\s*$')


def _one_column_per_assessment(df):
    """Swap the gradebook columns for one column per assessment, named
    e.g. 'Assessment 2: Learning Contract', holding the student's submission
    ('' when there is none). Which columns hold it is decided by
    student_tracker/parsers/gc_layout.py, shared with the other reports: in
    the Summer 2026 layout that's the "Submission link" columns, not the
    calculated "Max of all submissions/RePS" ones that read 0.00 for everyone."""
    headers = df.columns.tolist()
    rows = df.values.tolist()
    out = df[[c for c in headers if not GRADEBOOK_COL_RE.search(c)]].copy()
    plan = gc_layout.plan(headers)
    for a in plan:
        out[a.name] = [gc_layout.row_values(a, r)[0] for r in rows]
    out.attrs['assessments'] = [a.name for a in plan]
    return out


def get_assessment_cols(df):
    return list(df.attrs.get('assessments', []))


def short_name(col):
    return col.split('[')[0].strip()


def categorize(val):
    if pd.isna(val) or str(val).strip() == '':
        return 'No Submission'
    s = str(val).strip()
    if s in ('Needs Grading', 'Satisfactory', 'Unsatisfactory', 'Complete'):
        return s
    try:
        float(s)
        return 'Scored'
    except ValueError:
        return s


# -- Core logic --------------------------------------------------------------

def build_comparison(gc_early, gc_later, classlist):
    cl = classlist.copy()
    cl['Student ID'] = cl['Student ID'].astype(str).str.strip()
    join_cols = [c for c in ['Student ID', 'Discipline Subject', 'Discipline Class', 'Discipline Teacher'] if c in cl.columns]

    m_early = gc_early.merge(cl[join_cols], left_on='Username', right_on='Student ID', how='left')
    m_later = gc_later.merge(cl[join_cols], left_on='Username', right_on='Student ID', how='left')

    m_early = m_early[m_early['Availability'] == 'Yes'].copy()
    m_later = m_later[m_later['Availability'] == 'Yes'].copy()

    for df in [m_early, m_later]:
        df['Discipline Teacher'] = df['Discipline Teacher'].fillna('(no match)')
        df['Discipline Subject'] = df['Discipline Subject'].fillna('(no match)')
        df['Discipline Class'] = df['Discipline Class'].fillna('')

    return m_early, m_later


def aggregate_by_teacher(m_early, m_later, assessment_cols):
    results = {}
    common_uids = set(m_early['Username']) & set(m_later['Username'])
    e = m_early[m_early['Username'].isin(common_uids)].set_index('Username')
    l = m_later[m_later['Username'].isin(common_uids)].set_index('Username')

    for col in assessment_cols:
        if col not in e.columns or col not in l.columns:
            continue
        teacher_data = []
        for t in sorted(l['Discipline Teacher'].unique()):
            uids = l[l['Discipline Teacher'] == t].index
            n = len(uids)
            if n == 0:
                continue
            v1 = e.loc[e.index.isin(uids), col].reindex(uids).apply(categorize)
            v2 = l.loc[l.index.isin(uids), col].reindex(uids).apply(categorize)
            teacher_data.append({
                'Teacher': t, 'Students': n,
                'Sat_early': int((v1 == 'Satisfactory').sum()),
                'Sat_later': int((v2 == 'Satisfactory').sum()),
                'Unsat_early': int((v1 == 'Unsatisfactory').sum()),
                'Unsat_later': int((v2 == 'Unsatisfactory').sum()),
                'NG_early': int((v1 == 'Needs Grading').sum()),
                'NG_later': int((v2 == 'Needs Grading').sum()),
                'NS_early': int((v1 == 'No Submission').sum()),
                'NS_later': int((v2 == 'No Submission').sum()),
                'Sub_recovered': int(((v1 == 'No Submission') & (v2 != 'No Submission')).sum()),
                'Grade_recovered': int(((v1 == 'Unsatisfactory') & (v2 == 'Satisfactory')).sum()),
                'NG_cleared': int(((v1 == 'Needs Grading') & (v2 == 'Satisfactory')).sum()),
                'Pool_NS': int((v1 == 'No Submission').sum()),
                'Pool_Unsat': int((v1 == 'Unsatisfactory').sum()),
            })
        results[short_name(col)] = teacher_data
    return results


def aggregate_by_class(m_early, m_later, assessment_cols):
    results = {}
    common_uids = set(m_early['Username']) & set(m_later['Username'])
    e = m_early[m_early['Username'].isin(common_uids)].copy()
    l = m_later[m_later['Username'].isin(common_uids)].copy()
    e['Group'] = e['Discipline Subject'] + ' -- ' + e['Discipline Class'] + ' | ' + e['Discipline Teacher']
    l['Group'] = l['Discipline Subject'] + ' -- ' + l['Discipline Class'] + ' | ' + l['Discipline Teacher']
    e = e.set_index('Username')
    l = l.set_index('Username')

    for col in assessment_cols:
        if col not in e.columns or col not in l.columns:
            continue
        rows = []
        for grp in sorted(l['Group'].unique()):
            uids = l[l['Group'] == grp].index
            n = len(uids)
            if n == 0:
                continue
            v1 = e.loc[e.index.isin(uids), col].reindex(uids).apply(categorize)
            v2 = l.loc[l.index.isin(uids), col].reindex(uids).apply(categorize)
            parts = grp.split(' | ')
            rows.append({
                'Subject_Class': parts[0] if parts else grp,
                'Teacher': parts[1] if len(parts) > 1 else '',
                'Students': n,
                'Sat_early': int((v1 == 'Satisfactory').sum()),
                'Sat_later': int((v2 == 'Satisfactory').sum()),
                'Unsat_early': int((v1 == 'Unsatisfactory').sum()),
                'Unsat_later': int((v2 == 'Unsatisfactory').sum()),
                'NG_early': int((v1 == 'Needs Grading').sum()),
                'NG_later': int((v2 == 'Needs Grading').sum()),
                'NS_early': int((v1 == 'No Submission').sum()),
                'NS_later': int((v2 == 'No Submission').sum()),
                'Sub_recovered': int(((v1 == 'No Submission') & (v2 != 'No Submission')).sum()),
                'Grade_recovered': int(((v1 == 'Unsatisfactory') & (v2 == 'Satisfactory')).sum()),
            })
        results[short_name(col)] = rows
    return results


# -- Excel writer ------------------------------------------------------------

def write_header_row(ws, row, headers, S, col_start=1):
    for i, h in enumerate(headers):
        cell = ws.cell(row=row, column=col_start + i, value=h)
        cell.font = S['FONT_HEADER']
        cell.fill = S['FILL_HEADER']
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def write_data_row(ws, row, values, S, col_start=1, stripe=False):
    for i, v in enumerate(values):
        cell = ws.cell(row=row, column=col_start + i, value=v)
        cell.font = S['FONT_BODY']
        cell.border = S['THIN_BORDER']
        if stripe:
            cell.fill = S['FILL_STRIPE']
        cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=row, column=col_start).alignment = Alignment(horizontal='left', vertical='center')


def write_delta_cell(ws, row, col, val, S):
    cell = ws.cell(row=row, column=col, value=val)
    if val > 0:
        cell.font = S['FONT_DELTA_POS']
        cell.value = f'+{val}'
    elif val < 0:
        cell.font = S['FONT_DELTA_NEG']
    else:
        cell.font = S['FONT_DELTA_ZERO']
        cell.value = '--'
    cell.alignment = Alignment(horizontal='center')


def auto_width(ws, min_w=10, max_w=30):
    for col_cells in ws.columns:
        lengths = [len(str(c.value)) for c in col_cells if c.value]
        if lengths:
            ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max(max(lengths) + 2, min_w), max_w)


def write_overall(wb, subject, date_early, date_later, total_avail, by_teacher):
    S = get_styles()
    ws = wb.create_sheet('Overall')
    ws.sheet_properties.tabColor = '2C3E50'
    r = 1
    ws.cell(row=r, column=1, value=f'{subject} -- Grade Centre Comparison Report').font = S['FONT_TITLE']
    r += 1
    ws.cell(row=r, column=1, value=f'{date_early} -> {date_later}  -  {total_avail} available students').font = S['FONT_METRIC_LABEL']
    r += 2
    for aname, tdata in by_teacher.items():
        ws.cell(row=r, column=1, value=aname).font = S['FONT_SUBTITLE']
        r += 1
        total_n = sum(t['Students'] for t in tdata)
        sat_e = sum(t['Sat_early'] for t in tdata)
        sat_l = sum(t['Sat_later'] for t in tdata)
        ns_e = sum(t['NS_early'] for t in tdata)
        ns_l = sum(t['NS_later'] for t in tdata)
        ng_e = sum(t['NG_early'] for t in tdata)
        ng_l = sum(t['NG_later'] for t in tdata)
        unsat_e = sum(t['Unsat_early'] for t in tdata)
        unsat_l = sum(t['Unsat_later'] for t in tdata)
        sub_rec = sum(t['Sub_recovered'] for t in tdata)
        grd_rec = sum(t['Grade_recovered'] for t in tdata)

        write_header_row(ws, r, ['Status', 'Early', 'Later', 'Chg'], S)
        r += 1
        for i, (lbl, ev, lv) in enumerate([
            ('Satisfactory', sat_e, sat_l), ('Unsatisfactory', unsat_e, unsat_l),
            ('Needs Grading', ng_e, ng_l), ('No Submission', ns_e, ns_l),
            ('Subs Recovered', '', sub_rec), ('Grades Recovered', '', grd_rec)
        ]):
            delta = (lv - ev) if isinstance(ev, int) and isinstance(lv, int) else ''
            write_data_row(ws, r, [lbl, ev, lv, ''], S, stripe=(i % 2 == 0))
            if isinstance(delta, int):
                write_delta_cell(ws, r, 4, delta, S)
            r += 1
        sub_rate_e = (total_n - ns_e) / total_n if total_n > 0 else 0
        sub_rate_l = (total_n - ns_l) / total_n if total_n > 0 else 0
        sat_rate_e = sat_e / total_n if total_n > 0 else 0
        sat_rate_l = sat_l / total_n if total_n > 0 else 0
        ws.cell(row=r, column=1, value='Submission Rate').font = Font(name='Arial', size=10, bold=True)
        ws.cell(row=r, column=2, value=sub_rate_e).number_format = PCT_FMT
        ws.cell(row=r, column=3, value=sub_rate_l).number_format = PCT_FMT
        r += 1
        ws.cell(row=r, column=1, value='Satisfactory Rate').font = Font(name='Arial', size=10, bold=True)
        ws.cell(row=r, column=2, value=sat_rate_e).number_format = PCT_FMT
        ws.cell(row=r, column=3, value=sat_rate_l).number_format = PCT_FMT
        r += 2
    auto_width(ws)


def write_by_assessment(wb, by_teacher, date_early, date_later):
    S = get_styles()
    ws = wb.create_sheet('By Assessment')
    ws.sheet_properties.tabColor = '2980B9'
    r = 1
    for aname, tdata in by_teacher.items():
        ws.cell(row=r, column=1, value=aname).font = S['FONT_SUBTITLE']
        r += 1
        headers = ['Teacher', 'N', f'Sat ({date_early})', f'Sat ({date_later})', 'Sat Chg',
                    f'Unsat ({date_early})', f'Unsat ({date_later})', 'Unsat Chg',
                    f'NdGrd ({date_early})', f'NdGrd ({date_later})',
                    f'NoSub ({date_early})', f'NoSub ({date_later})', 'NoSub Chg',
                    'Sub Rec', 'Grd Rec']
        write_header_row(ws, r, headers, S)
        r += 1
        sorted_data = sorted(tdata, key=lambda x: x['Students'], reverse=True)
        for i, t in enumerate(sorted_data):
            if t['Teacher'] == '(no match)':
                continue
            vals = [t['Teacher'], t['Students'], t['Sat_early'], t['Sat_later'], '',
                    t['Unsat_early'], t['Unsat_later'], '', t['NG_early'], t['NG_later'],
                    t['NS_early'], t['NS_later'], '', t['Sub_recovered'], t['Grade_recovered']]
            write_data_row(ws, r, vals, S, stripe=(i % 2 == 0))
            write_delta_cell(ws, r, 5, t['Sat_later'] - t['Sat_early'], S)
            write_delta_cell(ws, r, 8, t['Unsat_later'] - t['Unsat_early'], S)
            write_delta_cell(ws, r, 13, t['NS_later'] - t['NS_early'], S)
            r += 1
        tot = {k: sum(t[k] for t in tdata if t['Teacher'] != '(no match)') for k in
               ['Students','Sat_early','Sat_later','Unsat_early','Unsat_later',
                'NG_early','NG_later','NS_early','NS_later','Sub_recovered','Grade_recovered']}
        vals = ['TOTAL', tot['Students'], tot['Sat_early'], tot['Sat_later'], '',
                tot['Unsat_early'], tot['Unsat_later'], '', tot['NG_early'], tot['NG_later'],
                tot['NS_early'], tot['NS_later'], '', tot['Sub_recovered'], tot['Grade_recovered']]
        write_data_row(ws, r, vals, S)
        for c in range(1, len(vals) + 1):
            ws.cell(row=r, column=c).font = Font(name='Arial', size=10, bold=True)
        write_delta_cell(ws, r, 5, tot['Sat_later'] - tot['Sat_early'], S)
        write_delta_cell(ws, r, 8, tot['Unsat_later'] - tot['Unsat_early'], S)
        write_delta_cell(ws, r, 13, tot['NS_later'] - tot['NS_early'], S)
        r += 2
    auto_width(ws)


def write_by_class(wb, by_class, date_early, date_later):
    S = get_styles()
    ws = wb.create_sheet('By Subject + Class')
    ws.sheet_properties.tabColor = '27AE60'
    r = 1
    for aname, rows in by_class.items():
        ws.cell(row=r, column=1, value=aname).font = S['FONT_SUBTITLE']
        r += 1
        headers = ['Subject -- Class', 'Teacher', 'N', 'Sat', 'Sat->', 'Sat Chg',
                    'Unsat', 'Unsat->', 'Unsat Chg', 'NoSub', 'NoSub->', 'NoSub Chg', 'Sub Rec', 'Grd Rec']
        write_header_row(ws, r, headers, S)
        r += 1
        for i, row in enumerate(sorted(rows, key=lambda x: x['Students'], reverse=True)):
            if row['Teacher'] == '(no match)':
                continue
            vals = [row['Subject_Class'], row['Teacher'], row['Students'],
                    row['Sat_early'], row['Sat_later'], '',
                    row['Unsat_early'], row['Unsat_later'], '',
                    row['NS_early'], row['NS_later'], '',
                    row['Sub_recovered'], row['Grade_recovered']]
            write_data_row(ws, r, vals, S, stripe=(i % 2 == 0))
            write_delta_cell(ws, r, 6, row['Sat_later'] - row['Sat_early'], S)
            write_delta_cell(ws, r, 9, row['Unsat_later'] - row['Unsat_early'], S)
            write_delta_cell(ws, r, 12, row['NS_later'] - row['NS_early'], S)
            r += 1
        r += 1
    auto_width(ws)


def write_leaderboard(wb, by_teacher, board_type='submission'):
    S = get_styles()
    if board_type == 'submission':
        title, tab_color = 'Submission Recovery', 'E67E22'
        metric_key, pool_key = 'Sub_recovered', 'Pool_NS'
        metric_label, pool_label = 'Submissions Recovered', 'Missing Pool'
    else:
        title, tab_color = 'Grade Recovery', '8E44AD'
        metric_key, pool_key = 'Grade_recovered', 'Pool_Unsat'
        metric_label, pool_label = 'Grades Recovered', 'Unsatisfactory Pool'

    ws = wb.create_sheet(title)
    ws.sheet_properties.tabColor = tab_color
    r = 1
    ws.cell(row=r, column=1, value=f'{title} Leaderboard').font = S['FONT_TITLE']
    r += 2

    teacher_totals = {}
    for aname, tdata in by_teacher.items():
        for t in tdata:
            if t['Teacher'] == '(no match)':
                continue
            name = t['Teacher']
            if name not in teacher_totals:
                teacher_totals[name] = {'Students': t['Students'], 'recovered': 0, 'pool': 0, 'details': {}}
            teacher_totals[name]['recovered'] += t[metric_key]
            teacher_totals[name]['pool'] += t[pool_key]
            teacher_totals[name]['details'][aname] = {'recovered': t[metric_key], 'pool': t[pool_key]}

    ranked = sorted([
        {'Teacher': n, 'Students': d['Students'], 'Recovered': d['recovered'],
         'Pool': d['pool'], 'Rate': d['recovered'] / d['pool'] if d['pool'] > 0 else 0,
         'details': d['details']}
        for n, d in teacher_totals.items()
    ], key=lambda x: (-x['Rate'], -x['Recovered']))

    ranked_with = [x for x in ranked if x['Pool'] > 0]
    ranked_without = [x for x in ranked if x['Pool'] == 0]
    assessment_names = list(by_teacher.keys())

    headers = ['Rank', 'Teacher', 'Students', metric_label, pool_label, 'Recovery %'] + assessment_names
    write_header_row(ws, r, headers, S)
    r += 1

    podium = [S['FILL_GOLD'], S['FILL_SILVER'], S['FILL_BRONZE']]
    for i, t in enumerate(ranked_with):
        rank = i + 1
        vals = [rank, t['Teacher'], t['Students'], t['Recovered'], t['Pool'], t['Rate']]
        for an in assessment_names:
            d = t['details'].get(an, {})
            rec, pool = d.get('recovered', 0), d.get('pool', 0)
            vals.append(f'{rec}/{pool}' if pool > 0 else '--')
        write_data_row(ws, r, vals, S, stripe=(i % 2 == 0))
        ws.cell(row=r, column=6).number_format = PCT_FMT
        if t['Recovered'] > 0:
            ws.cell(row=r, column=4).font = S['FONT_DELTA_POS']
        if rank <= 3 and t['Recovered'] > 0:
            for c in range(1, len(vals) + 1):
                ws.cell(row=r, column=c).fill = podium[rank - 1]
        r += 1

    if ranked_without:
        r += 1
        ws.cell(row=r, column=1, value='Teachers with no outstanding items to recover:').font = S['FONT_METRIC_LABEL']
        r += 1
        for t in sorted(ranked_without, key=lambda x: x['Teacher']):
            ws.cell(row=r, column=2, value=t['Teacher']).font = S['FONT_BODY']
            ws.cell(row=r, column=3, value=t['Students']).font = S['FONT_BODY']
            r += 1
    auto_width(ws)


def generate_excel(subject, date_early, date_later, total_avail, by_teacher, by_class):
    wb = Workbook()
    wb.remove(wb.active)
    write_overall(wb, subject, date_early, date_later, total_avail, by_teacher)
    write_by_assessment(wb, by_teacher, date_early, date_later)
    write_by_class(wb, by_class, date_early, date_later)
    write_leaderboard(wb, by_teacher, board_type='submission')
    write_leaderboard(wb, by_teacher, board_type='grade')
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# -- Streamlit display ------------------------------------------------------

def show_overall(by_teacher, total_avail):
    for aname, tdata in by_teacher.items():
        st.markdown(f"#### {aname}")
        total_n = sum(t['Students'] for t in tdata)
        sat_e = sum(t['Sat_early'] for t in tdata)
        sat_l = sum(t['Sat_later'] for t in tdata)
        ns_e = sum(t['NS_early'] for t in tdata)
        ns_l = sum(t['NS_later'] for t in tdata)
        sub_rec = sum(t['Sub_recovered'] for t in tdata)
        grd_rec = sum(t['Grade_recovered'] for t in tdata)

        c1, c2, c3, c4 = st.columns(4)
        sub_rate = (total_n - ns_l) / total_n * 100 if total_n > 0 else 0
        sat_rate = sat_l / total_n * 100 if total_n > 0 else 0
        c1.metric("Submission Rate", f"{sub_rate:.1f}%", delta=f"{ns_e - ns_l} fewer missing")
        c2.metric("Satisfactory Rate", f"{sat_rate:.1f}%", delta=f"+{sat_l - sat_e}")
        c3.metric("Subs Recovered", sub_rec)
        c4.metric("Grades Recovered", grd_rec)


def show_by_assessment(by_teacher, date_early, date_later):
    for aname, tdata in by_teacher.items():
        st.markdown(f"#### {aname}")
        rows = []
        for t in sorted(tdata, key=lambda x: x['Students'], reverse=True):
            if t['Teacher'] == '(no match)':
                continue
            rows.append({
                'Teacher': t['Teacher'], 'N': t['Students'],
                f'Sat ({date_early})': t['Sat_early'], f'Sat ({date_later})': t['Sat_later'],
                'Sat Chg': t['Sat_later'] - t['Sat_early'],
                f'Unsat ({date_early})': t['Unsat_early'], f'Unsat ({date_later})': t['Unsat_later'],
                f'NoSub ({date_early})': t['NS_early'], f'NoSub ({date_later})': t['NS_later'],
                'NoSub Chg': t['NS_later'] - t['NS_early'],
                'Sub Rec': t['Sub_recovered'], 'Grd Rec': t['Grade_recovered'],
            })
        if rows:
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


def show_by_class(by_class):
    for aname, rows in by_class.items():
        st.markdown(f"#### {aname}")
        display = []
        for row in sorted(rows, key=lambda x: x['Students'], reverse=True):
            if row['Teacher'] == '(no match)':
                continue
            display.append({
                'Subject -- Class': row['Subject_Class'], 'Teacher': row['Teacher'],
                'N': row['Students'],
                'Sat ->': f"{row['Sat_early']} -> {row['Sat_later']}",
                'Sat Chg': row['Sat_later'] - row['Sat_early'],
                'NoSub ->': f"{row['NS_early']} -> {row['NS_later']}",
                'NoSub Chg': row['NS_later'] - row['NS_early'],
                'Sub Rec': row['Sub_recovered'], 'Grd Rec': row['Grade_recovered'],
            })
        if display:
            st.dataframe(pd.DataFrame(display), use_container_width=True, hide_index=True)


def show_leaderboard(by_teacher, board_type='submission'):
    if board_type == 'submission':
        metric_key, pool_key = 'Sub_recovered', 'Pool_NS'
        metric_label, pool_label = 'Recovered', 'Pool'
    else:
        metric_key, pool_key = 'Grade_recovered', 'Pool_Unsat'
        metric_label, pool_label = 'Recovered', 'Pool'

    teacher_totals = {}
    for aname, tdata in by_teacher.items():
        for t in tdata:
            if t['Teacher'] == '(no match)':
                continue
            name = t['Teacher']
            if name not in teacher_totals:
                teacher_totals[name] = {'Students': t['Students'], 'recovered': 0, 'pool': 0}
            teacher_totals[name]['recovered'] += t[metric_key]
            teacher_totals[name]['pool'] += t[pool_key]

    ranked = sorted([
        {'Teacher': n, 'Students': d['Students'], metric_label: d['recovered'],
         pool_label: d['pool'],
         'Recovery %': f"{d['recovered']/d['pool']*100:.1f}%" if d['pool'] > 0 else 'n/a'}
        for n, d in teacher_totals.items() if d['pool'] > 0
    ], key=lambda x: (
        -teacher_totals[x['Teacher']]['recovered'] / teacher_totals[x['Teacher']]['pool']
        if teacher_totals[x['Teacher']]['pool'] > 0 else 0,
        -teacher_totals[x['Teacher']]['recovered']
    ))

    for i, r in enumerate(ranked):
        medal = {0: '[1st]', 1: '[2nd]', 2: '[3rd]'}.get(i, '')
        r['Rank'] = f"{medal} {i+1}" if r[metric_label] > 0 and medal else i + 1

    if ranked:
        df = pd.DataFrame(ranked)[['Rank', 'Teacher', 'Students', metric_label, pool_label, 'Recovery %']]
        st.dataframe(df, use_container_width=True, hide_index=True)
    else:
        st.info("No teachers had items to recover.")


# -- Page UI -----------------------------------------------------------------

st.title("[GC] GC Comparison Report")
st.caption("Upload two Blackboard Grade Centre snapshots and a collated classlist to compare.")

gc_files = st.sidebar.file_uploader(
    "Grade Centre exports (.xls)", type=['xls', 'csv', 'tsv'],
    accept_multiple_files=True,
    help="Upload exactly 2 GC exports from different dates"
)
cl_file = st.sidebar.file_uploader(
    "Collated classlist (.xlsx)", type=['xlsx'],
    help="The classlist mapping Student ID -> Teacher"
)

if gc_files and cl_file and len(gc_files) == 2:
    d1 = extract_date(gc_files[0].name)
    d2 = extract_date(gc_files[1].name)
    if d1 and d2 and d1 > d2:
        gc_files = [gc_files[1], gc_files[0]]
        d1, d2 = d2, d1

    date_early = d1.strftime('%d %b') if d1 else 'Early'
    date_later = d2.strftime('%d %b') if d2 else 'Later'
    subject = extract_subject(gc_files[0].name)

    with st.spinner('Parsing files...'):
        gc_early = parse_gc(gc_files[0])
        gc_later = parse_gc(gc_files[1])
        cl = pd.read_excel(cl_file, sheet_name=0)

    with st.spinner('Comparing snapshots...'):
        m_early, m_later = build_comparison(gc_early, gc_later, cl)
        total_avail = len(m_later)
        matched = (m_later['Discipline Teacher'] != '(no match)').sum()
        assessment_cols = get_assessment_cols(gc_later)
        by_teacher = aggregate_by_teacher(m_early, m_later, assessment_cols)
        by_class = aggregate_by_class(m_early, m_later, assessment_cols)

    st.markdown(f"### {subject} -- {date_early} -> {date_later}")
    st.caption(f"{total_avail} available students - {matched} matched to teachers - {len(assessment_cols)} assessments detected")

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "[1] Overall", "[2] By Assessment", "[3] By Subject + Class",
        "[4] Submission Recovery", "[5] Grade Recovery"
    ])

    with tab1:
        show_overall(by_teacher, total_avail)
    with tab2:
        show_by_assessment(by_teacher, date_early, date_later)
    with tab3:
        show_by_class(by_class)
    with tab4:
        st.subheader("Submission Recovery Leaderboard")
        st.caption("Ranked by recovery rate -- who got the most missing students to submit")
        show_leaderboard(by_teacher, 'submission')
    with tab5:
        st.subheader("Grade Recovery Leaderboard")
        st.caption("Ranked by recovery rate -- who converted the most Unsatisfactory -> Satisfactory")
        show_leaderboard(by_teacher, 'grade')

    st.divider()
    with st.spinner('Generating Excel report...'):
        excel_buf = generate_excel(subject, date_early, date_later, total_avail, by_teacher, by_class)

    st.download_button(
        label="[DL] Download Excel Report",
        data=excel_buf,
        file_name=f"{subject}_GC_Comparison_{date_early.replace(' ', '')}_{date_later.replace(' ', '')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

elif gc_files and len(gc_files) != 2:
    st.warning("Upload exactly 2 GC export files (an earlier and a later snapshot).")
elif gc_files and not cl_file:
    st.info("Now upload the collated classlist.")
elif cl_file and not gc_files:
    st.info("Now upload the two GC export files.")
else:
    st.info("Upload your files in the sidebar to get started.")
