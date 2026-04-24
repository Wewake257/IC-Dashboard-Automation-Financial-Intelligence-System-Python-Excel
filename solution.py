# -*- coding: utf-8 -*-
"""
IC Single-Screen Dashboard Generator — Ultimate Command Center Edition
======================================================================
Organisation: Growth VC Fund
Role: AI-Enabled Excel & Dashboard Integration Specialist

Description:
Ingests unstructured MIS, AOP, and BM files and generates a highly presented, 
single-screen "One-Pager" Excel dashboard for the IC. 
Includes all advanced components (RAG Scorecard, Variance Analysis, Monthly Trends) 
on a single sheet, plus the original uploaded HTML interactive dashboard.
"""

import pandas as pd
import numpy as np
import os, sys, warnings, json
from datetime import datetime
from dateutil.relativedelta import relativedelta

warnings.filterwarnings('ignore')

COMPANY_NAME = 'AlphaTech Pvt Ltd'

# ══════════════════════════════════════════════════════════════════════════════
# TAXONOMY MAPPING ENGINE
# ══════════════════════════════════════════════════════════════════════════════
TAXONOMY_MAPPING_DICT = {
    'Revenue':      ['gross revenue', 'total revenue', 'revenue (gross)', 'revenue'],
    'Net Revenue':  ['net sales', 'net revenue', 'revenue (net)'],
    'COGS':         ['cost of goods sold', 'direct costs (cogs)', 'cost of sales', 'direct cost'],
    'Gross Profit': ['gross profit', 'gross margin'],
    'Total Opex':   ['employee costs', 'personnel expenses', 'opex — people',
                     'marketing & distribution', 'sales & marketing', 'opex — go-to-market',
                     'other operating expenses', 'g&a / overheads', 'opex — other',
                     'employee', 'personnel', 'marketing', 'g&a', 'overhead',
                     'go-to-market', 'other operating', 'people', 'sales &'],
    'EBITDA':       ['ebitda', 'operating ebitda'],
    'D&A':          ['depreciation & amortisation', 'depreciation', 'd&a'],
    'EBIT':         ['ebit', 'operating ebit'],
    'Interest':     ['interest expense', 'finance costs', 'interest & finance charges',
                     'interest', 'finance cost'],
    'PBT':          ['profit before tax', 'pbt', 'pre-tax income', 'before tax', 'pre-tax', 'pre tax'],
    'PAT':          ['pat (profit after tax)', 'net profit', 'net income', 'profit after tax',
                     'pat', 'after tax'],
}

ADDITIVE_METRICS  = {'Total Opex'}
METRIC_ORDER = ['Revenue', 'Net Revenue', 'COGS', 'Gross Profit', 'Total Opex',
                'EBITDA', 'D&A', 'EBIT', 'Interest', 'PBT', 'PAT']
COST_METRICS = {'COGS', 'Total Opex', 'D&A', 'Interest'}
KEY_METRICS  = {'Revenue', 'Gross Profit', 'EBITDA', 'EBIT', 'PAT'}

def dynamic_map(label):
    if pd.isna(label): return None
    lbl = str(label).lower().strip()
    if 'gross revenue' in lbl or ('revenue' in lbl and 'net' not in lbl and 'gross' in lbl): return 'Revenue'
    if lbl in ('revenue', 'sales', 'total revenue') or 'total revenue' in lbl: return 'Revenue'
    if 'net sales' in lbl or 'net revenue' in lbl or 'revenue (net)' in lbl: return 'Net Revenue'
    if 'discount' in lbl or 'rebate' in lbl or 'trade discount' in lbl or 'returns' in lbl: return None
    if 'cogs' in lbl or 'cost of goods' in lbl or 'cost of sales' in lbl or 'direct cost' in lbl: return 'COGS'
    if 'gross profit' in lbl or 'gross margin' in lbl: return 'Gross Profit'
    if 'ebitda' in lbl or 'operating ebitda' in lbl: return 'EBITDA'
    if 'depreciation' in lbl or 'amortis' in lbl or 'amortiz' in lbl or 'd&a' in lbl: return 'D&A'
    if 'ebit' in lbl and 'ebitda' not in lbl: return 'EBIT'
    if 'interest' in lbl or 'finance cost' in lbl: return 'Interest'
    if 'pbt' in lbl or 'before tax' in lbl or 'pre-tax' in lbl or 'pre tax' in lbl: return 'PBT'
    if 'pat' in lbl or 'after tax' in lbl or 'net income' in lbl or 'profit after tax' in lbl: return 'PAT'
    if 'tax expense' in lbl or 'income tax' in lbl or ('tax' in lbl and 'pre' not in lbl and 'before' not in lbl and 'after' not in lbl): return None
    if any(x in lbl for x in ['opex', 'employee', 'personnel', 'marketing', 'g&a', 'overhead', 'go-to-market', 'other operating', 'people', 'sales &']): return 'Total Opex'
    return None

# ══════════════════════════════════════════════════════════════════════════════
# DATA INGESTION & NORMALIZATION
# ══════════════════════════════════════════════════════════════════════════════
def _find_header_row(df, keywords):
    for i, row in df.iterrows():
        valid_cells = [v for v in row.values if pd.notna(v) and str(v).strip() != '']
        if len(valid_cells) < 2: continue
        if any(kw in str(v).lower() for v in valid_cells for kw in keywords): return i
    return 0

def _parse_file(path, header_keywords):
    xl = pd.ExcelFile(path)
    df_raw, found_hr = None, 0
    for sheet in xl.sheet_names:
        candidate = pd.read_excel(xl, sheet_name=sheet, header=None)
        hr = _find_header_row(candidate, header_keywords)
        header_str = ' '.join(str(v).lower() for v in candidate.iloc[hr].values)
        if any(kw in header_str for kw in header_keywords):
            df_raw, found_hr = candidate, hr
            break
    if df_raw is None:
        df_raw = pd.read_excel(xl, sheet_name=0, header=None)
        found_hr = _find_header_row(df_raw, header_keywords)

    raw_cols = df_raw.iloc[found_hr].tolist()
    seen, dedup_cols = {}, []
    for c in raw_cols:
        cs = str(c)
        if cs in seen:
            seen[cs] += 1
            dedup_cols.append(f"{cs}_{seen[cs]}")
        else:
            seen[cs] = 0
            dedup_cols.append(cs)
            
    df_raw.columns = dedup_cols
    df = df_raw.iloc[found_hr + 1:].reset_index(drop=True).copy()
    df.rename(columns={df.columns[0]: 'Label'}, inplace=True)
    df['Metric'] = df['Label'].apply(dynamic_map)

    num_cols = [c for c in df.columns if c not in ['Label', 'Metric', 'Units', 'Unit']]
    for c in num_cols: df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)

    pre_agg = df.copy()
    result_rows = []
    for metric in df['Metric'].dropna().unique():
        subset = df[df['Metric'] == metric]
        if metric in ADDITIVE_METRICS:
            agg_vals = subset[num_cols].sum()
        else:
            if len(subset) > 1:
                agg_vals = subset.loc[subset[num_cols].abs().sum(axis=1).idxmax(), num_cols]
            else:
                agg_vals = subset[num_cols].iloc[0]
        row_dict = {'Metric': metric}
        row_dict.update(agg_vals.to_dict())
        result_rows.append(row_dict)
    
    agg_df = pd.DataFrame(result_rows) if result_rows else pd.DataFrame(columns=['Metric'] + num_cols)
    return agg_df, pre_agg

def parse_mis(path): return _parse_file(path, ['line item', 'metric', 'p&l', 'description', 'particulars', 'particular'])
def parse_aop(path): return _parse_file(path, ['metric', 'item', 'revenue', 'line', 'description', 'p&l', 'particulars', 'particular'])
def parse_bm(path):  return _parse_file(path, ['p&l', 'item', 'revenue', 'line', 'metric', 'description', 'particulars', 'particular'])

def parse_date(s):
    s = str(s).strip()
    for fmt in ['%b-%y', '%b-%Y', '%B-%y', '%B-%Y', '%b %y', '%b %Y', '%B %y', '%B %Y', '%m/%Y', '%Y-%m']:
        try: return pd.to_datetime(s, format=fmt)
        except: pass
    try: return pd.to_datetime(s)
    except: return None

def get_date_cols(df, exclude_py=False):
    result = {}
    for c in df.columns:
        cs = str(c)
        if any(x in cs for x in ['Metric', 'Label', 'Unit', 'Units']) or (exclude_py and ('(PY)' in cs or '(LY)' in cs)): continue
        clean = cs.replace('(PY)', '').replace('(LY)', '').replace('Actuals', '').strip().split('\n')[0].strip()
        dt = parse_date(clean)
        if dt and 2015 <= dt.year <= 2035: result[c] = dt
    return result

def get_col(date_dict, target_dt):
    if target_dt is None: return None
    for col, dt in date_dict.items():
        if dt.year == target_dt.year and dt.month == target_dt.month: return col
    return None

def pct_change(curr, prev): return 0.0 if prev == 0 else (curr - prev) / abs(prev)

def val(df, metric, col):
    if col is None: return 0.0
    row = df[df['Metric'] == metric]
    return float(row[col].values[0]) if not row.empty and col in df.columns and pd.notna(row[col].values[0]) else 0.0

def sum_val(df, metric, cols):
    row = df[df['Metric'] == metric]
    valid = [c for c in cols if c in df.columns]
    return float(row[valid].sum(axis=1).values[0]) if not row.empty and valid else 0.0

def find_file(keyword):
    matches = [f for f in os.listdir('.') if keyword.lower() in f.lower() and not f.startswith('~') and f.endswith(('.xlsx', '.csv'))]
    if not matches: raise FileNotFoundError(f"Missing file containing '{keyword}'")
    return sorted(matches, key=len)[0]

def _build_ly_dates(df_mis_cols, mis_act_dates, fy_year):
    py_dates = {}
    for c in df_mis_cols:
        cs = str(c)
        if '(PY)' in cs or '(LY)' in cs:
            dt = parse_date(cs.replace('(PY)', '').replace('(LY)', '').strip().split('\n')[0].strip())
            if dt and 2015 <= dt.year <= 2035: py_dates[c] = dt
    if py_dates: return py_dates
    return {c: dt for c, dt in mis_act_dates.items() if datetime(fy_year - 2, 4, 1) <= dt <= datetime(fy_year - 1, 3, 31)}

def _get_quarter_cols(mis_act_dates, quarter, current_date, fy_year):
    fy_start_year = fy_year - 1
    q_start = {1: datetime(fy_start_year, 4, 1), 2: datetime(fy_start_year, 7, 1), 3: datetime(fy_start_year, 10, 1), 4: datetime(fy_year, 1, 1)}[quarter]
    cols = []
    t = q_start
    while t <= current_date:
        if get_col(mis_act_dates, t): cols.append(get_col(mis_act_dates, t))
        t += relativedelta(months=1)
    return cols

def _find_bm_col(bm_cols, quarter, fy_str, fy_year):
    q_s, q_e = {1: ('apr', 'jun'), 2: ('jul', 'sep'), 3: ('oct', 'dec'), 4: ('jan', 'mar')}[quarter]
    yr2, yr4 = str(fy_year)[-2:], str(fy_year)
    for pat in [
        lambda c: f'q{quarter}' in str(c).lower() and fy_str.lower() in str(c).lower(),
        lambda c: f'q{quarter}' in str(c).lower() and yr2 in str(c).lower(),
        lambda c: f'q{quarter}' in str(c).lower() and yr4 in str(c).lower(),
        lambda c: f'quarter {quarter}' in str(c).lower() and (fy_str.lower() in str(c).lower() or yr4 in str(c).lower()),
        lambda c: q_s in str(c).lower() and q_e in str(c).lower(),
        lambda c: f'q{quarter}' in str(c).lower()
    ]:
        match = next((c for c in bm_cols if pat(c)), None)
        if match: return match
    return None

# ══════════════════════════════════════════════════════════════════════════════
# CORE CALCULATION ENGINE
# ══════════════════════════════════════════════════════════════════════════════
def build_data():
    df_mis, df_mis_raw = parse_mis(find_file('MIS'))
    df_aop, df_aop_raw = parse_aop(find_file('AOP'))
    df_bm, df_bm_raw   = parse_bm(find_file('Business'))

    mis_act_dates = get_date_cols(df_mis, exclude_py=True)
    if not mis_act_dates: raise ValueError("MIS file has no recognisable date columns.")
    current_date = max(mis_act_dates.values())
    fy_year      = current_date.year + 1 if current_date.month >= 4 else current_date.year
    fy_str       = f"FY{str(fy_year)[-2:]}"
    fy_long      = f"{fy_year-1}–{str(fy_year)[-2:]}"
    quarter      = (current_date.month - 4) % 12 // 3 + 1
    q_str        = f"Q{quarter} {fy_str}"
    current_month_str = current_date.strftime('%b-%y')
    ly_month_str = (current_date - relativedelta(years=1)).strftime('%b-%y')
    
    mis_py_dates = _build_ly_dates(df_mis.columns.tolist(), mis_act_dates, fy_year)
    aop_dates    = get_date_cols(df_aop)
    bm_cols      = [c for c in df_bm.columns if c not in ['Metric', 'Label', 'Unit', 'Units']]
    
    ytd_months = []
    t = current_date
    while True:
        ytd_months.append(t)
        if t.month == 4: break
        t -= relativedelta(months=1)

    cols_mis_ytd  = [get_col(mis_act_dates, d) for d in ytd_months if get_col(mis_act_dates, d)]
    cols_mis_ly   = [get_col(mis_py_dates, d - relativedelta(years=1)) for d in ytd_months if get_col(mis_py_dates, d - relativedelta(years=1))]
    cols_aop_ytd  = [get_col(aop_dates, d) for d in ytd_months if get_col(aop_dates, d)]
    cols_mis_q    = _get_quarter_cols(mis_act_dates, quarter, current_date, fy_year)
    
    bm_q_col      = _find_bm_col(bm_cols, quarter, fy_str, fy_year)
    bm_ytd_cols   = []
    for qi in range(1, quarter + 1):
        c = _find_bm_col(bm_cols, qi, fy_str, fy_year)
        if c and c not in bm_ytd_cols: bm_ytd_cols.append(c)

    mis_period_col = get_col(mis_act_dates, current_date)
    mis_ly_col     = get_col(mis_py_dates, current_date - relativedelta(years=1))
    aop_period_col = get_col(aop_dates, current_date)

    json_rows, excel_rows = [], []

    for metric in METRIC_ORDER:
        ap   = val(df_mis, metric, mis_period_col)
        lyp  = val(df_mis, metric, mis_ly_col)
        aytd = sum_val(df_mis, metric, cols_mis_ytd)
        lyytd= sum_val(df_mis, metric, cols_mis_ly)
        aopp = val(df_aop, metric, aop_period_col)
        aopy = sum_val(df_aop, metric, cols_aop_ytd)
        aq   = sum_val(df_mis, metric, cols_mis_q)
        bq   = val(df_bm,  metric, bm_q_col)
        by   = sum_val(df_bm,  metric, bm_ytd_cols)

        json_rows.append({
            'metric': metric, 'isCost': metric in COST_METRICS,
            'actPeriod': ap, 'lyPeriod': lyp, 'actYTD': aytd, 'lyYTD': lyytd,
            'aopPeriod': aopp, 'aopYTD': aopy, 'actQ3': aq, 'bmQ3': bq, 'bmYTD': by,
        })
        
        excel_rows.append({
            'Metric': metric,
            'Act Period': ap, 'LY Period': lyp, 'YoY %': pct_change(ap, lyp),
            'Act YTD': aytd, 'LY YTD': lyytd, 'YTD YoY %': pct_change(aytd, lyytd),
            'AOP Period': aopp, 'vs AOP %': pct_change(ap, aopp),
            'AOP YTD': aopy, 'YTD vs AOP %': pct_change(aytd, aopy),
            'Act Qtr': aq, 'BM Qtr': bq, 'vs BM Qtr %': pct_change(aq, bq),
            'BM YTD': by, 'YTD vs BM %': pct_change(aytd, by),
        })

    meta = {
        'company': COMPANY_NAME,
        'current_month': current_month_str,
        'ly_month': ly_month_str,
        'fy': fy_str,
        'fy_long': fy_long,
        'quarter': q_str,
        '_mis_act_dates': mis_act_dates,
        '_df_mis': df_mis,
        '_aop_dates_raw': aop_dates,
        '_df_aop_raw': df_aop,
        '_mis_py_dates': mis_py_dates,
        '_current_date': current_date
    }
    return pd.DataFrame(excel_rows), json_rows, meta

def compute_inferences(json_rows):
    g = {r['metric']: r for r in json_rows}
    def pct(a, b): return 0 if b == 0 else (a - b) / abs(b)
    def pp(v):     return f"{'+' if v >= 0 else ''}{v * 100:.1f}%"
    def mn(v):     return f"₹{abs(v):,.0f} Mn"

    rev, gp, ebitda, pat = g.get('Revenue', {}), g.get('Gross Profit', {}), g.get('EBITDA', {}), g.get('PAT', {})
    cogs, opex = g.get('COGS', {}), g.get('Total Opex', {})

    base  = rev.get('actYTD', 1) or 1
    aopB  = rev.get('aopYTD', 1) or 1
    lyB   = rev.get('lyYTD',  1) or 1

    gpM    = gp.get('actYTD',    0) / base
    gpMA   = gp.get('aopYTD',   0) / aopB
    gpMLY  = gp.get('lyYTD',    0) / lyB
    ebtM   = ebitda.get('actYTD', 0) / base
    ebtMA  = ebitda.get('aopYTD',0) / aopB

    revYoY  = pct(rev.get('actYTD', 0), rev.get('lyYTD', 0))
    patYoY  = pct(pat.get('actYTD', 0), pat.get('lyYTD', 0))
    revAOP  = pct(rev.get('actYTD', 0), rev.get('aopYTD', 0))
    cogsAOP = pct(cogs.get('actYTD', 0), cogs.get('aopYTD', 0))
    opexAOP = pct(opex.get('actYTD', 0), opex.get('aopYTD', 0))

    cost_health = "Under-spending on cost lines (Favorable)" if cogsAOP < 0 and opexAOP < 0 else "Monitoring required on cost overruns"

    inferences = {}
    inferences['Top Line & Bottom Line'] = f"Revenue grew {pp(revYoY)} YoY to {mn(rev.get('actYTD', 0))}. PAT is tracking {pp(patYoY)} compared to the same period last year."
    inferences['Margin Profile'] = f"Gross Margin currently stands at {gpM*100:.1f}% (vs AOP target of {gpMA*100:.1f}%). EBITDA Margin is {ebtM*100:.1f}% (vs AOP {ebtMA*100:.1f}%)."
    inferences['Plan vs Actuals'] = f"Revenue is {pp(revAOP)} vs AOP. EBITDA is {pp(pct(ebitda.get('actYTD',0), ebitda.get('aopYTD',0)))} vs AOP. {cost_health}."
    return inferences

# ══════════════════════════════════════════════════════════════════════════════
# EXCEL WRITER (Client-Ready One-Pager - Ultimate Edition)
# ══════════════════════════════════════════════════════════════════════════════
def write_single_sheet_dashboard(df, meta, inferences):
    output = 'dashboard_output.xlsx'
    writer = pd.ExcelWriter(output, engine='xlsxwriter')
    wb = writer.book
    ws = wb.add_worksheet('Executive Dashboard')
    
    ws.hide_gridlines(2); ws.set_zoom(80)
    
    # Palette
    NAVY     = '#0F172A'; SLATE    = '#334155'
    WHITE    = '#FFFFFF'; SURFACE  = '#F8FAFC' 
    ORANGE   = '#EA580C'; BORDER   = '#E2E8F0'
    GREEN_FG = '#15803D'; GREEN_BG = '#DCFCE7'
    RED_FG   = '#B91C1C'; RED_BG   = '#FEE2E2'
    AMBER_FG = '#B45309'; AMBER_BG = '#FEF3C7'

    def f(**kw): return wb.add_format({'font_name': 'Segoe UI', **kw})

    # Formats
    f_dash_title = f(font_size=20, bold=True, font_color=WHITE, bg_color=NAVY, valign='vcenter', indent=1)
    f_dash_meta  = f(font_size=11, font_color='#94A3B8', bg_color=NAVY, valign='vcenter', align='right', right=1)
    
    f_kpi_title  = f(font_size=12, font_color=SLATE, bold=True, bg_color=WHITE, align='center', top=1, left=1, right=1)
    f_kpi_val    = f(font_size=24, font_color=NAVY, bold=True, bg_color=WHITE, align='center', left=1, right=1, num_format='₹#,##0')
    
    f_inf_title  = f(font_size=12, font_color=NAVY, bold=True, bg_color=SURFACE, bottom=1, border_color=ORANGE, indent=1, valign='vcenter')
    f_inf_body   = f(font_size=11, font_color=SLATE, bg_color=WHITE, text_wrap=True, valign='top')

    f_tbl_super  = f(font_size=11, font_color=WHITE, bold=True, bg_color=NAVY, align='center', border=1, border_color=BORDER, valign='vcenter')
    f_tbl_hdr    = f(font_size=10, font_color=SLATE, bold=True, bg_color=SURFACE, align='center', border=1, border_color=BORDER, text_wrap=True, valign='vcenter')
    
    f_tbl_met_w = f(font_size=11, font_color=NAVY, bold=True, bg_color=WHITE,   border=1, border_color=BORDER, indent=1)
    f_tbl_met_a = f(font_size=11, font_color=NAVY, bold=True, bg_color=SURFACE, border=1, border_color=BORDER, indent=1)
    
    f_tbl_num_w = f(font_size=11, font_color=NAVY, bg_color=WHITE,   align='right', border=1, border_color=BORDER, num_format='#,##0;(#,##0);"-"')
    f_tbl_num_a = f(font_size=11, font_color=NAVY, bg_color=SURFACE, align='right', border=1, border_color=BORDER, num_format='#,##0;(#,##0);"-"')
    
    f_up_good = f(font_size=11, font_color=GREEN_FG, bg_color=GREEN_BG, bold=True, align='center', border=1, border_color=BORDER, num_format='▲ 0.0%')
    f_dn_bad  = f(font_size=11, font_color=RED_FG,   bg_color=RED_BG,   bold=True, align='center', border=1, border_color=BORDER, num_format='▼ 0.0%')
    f_up_bad  = f(font_size=11, font_color=RED_FG,   bg_color=RED_BG,   bold=True, align='center', border=1, border_color=BORDER, num_format='▲ 0.0%')
    f_dn_good = f(font_size=11, font_color=GREEN_FG, bg_color=GREEN_BG, bold=True, align='center', border=1, border_color=BORDER, num_format='▼ 0.0%')
    f_flat    = f(font_size=11, font_color=AMBER_FG, bg_color=AMBER_BG, bold=True, align='center', border=1, border_color=BORDER, num_format='- 0.0%')
    f_nm      = f(font_size=10, font_color='#94A3B8', bg_color=WHITE, align='center', border=1, border_color=BORDER, italic=True)

    f_rag_g = f(font_size=10, bold=True, bg_color=GREEN_FG, font_color=WHITE, align='center', border=1, border_color=BORDER, num_format='0.0%')
    f_rag_r = f(font_size=10, bold=True, bg_color=RED_FG,   font_color=WHITE, align='center', border=1, border_color=BORDER, num_format='0.0%')
    f_rag_a = f(font_size=10, bold=True, bg_color=AMBER_FG, font_color=WHITE, align='center', border=1, border_color=BORDER, num_format='0.0%')
    
    def get_var_fmt(val, is_cost):
        if abs(val) > 9.99: return 'nm' 
        if val > 0.005:   return f_up_bad if is_cost else f_up_good
        elif val < -0.005:return f_dn_good if is_cost else f_dn_bad
        return f_flat

    def rag_fmt(v, is_cost):
        pos_good = not is_cost
        if (v > 0.01 and pos_good) or (v < -0.01 and is_cost): return f_rag_g, v
        elif (v < -0.01 and pos_good) or (v > 0.01 and is_cost): return f_rag_r, v
        else: return f_rag_a, v

    # Set Widths
    ws.set_column('A:A', 2); ws.set_column('B:B', 22); ws.set_column('C:Q', 10.5)
    ws.set_column('R:S', 2); ws.set_column('T:Z', 12)

    # 1. Header Bar
    ws.merge_range('B2:M2', f"   COMPANY MANAGEMENT DASHBOARD — {meta['company'].upper()}", f_dash_title)
    ws.merge_range('N2:Q2', f"FY: {meta['fy']}   |   Period: {meta['current_month']}   |   Currency: INR Mn   ", f_dash_meta)
    ws.set_row(1, 35)
    
    # 2. Top KPI Ribbon
    kpis = ['Revenue', 'Gross Profit', 'EBITDA', 'PAT', 'Total Opex']
    start_col = 1
    for kpi in kpis:
        kpi_df = df[df['Metric'] == kpi]
        if kpi_df.empty: 
            start_col += 3; continue
        row_data = kpi_df.iloc[0]
        
        ws.merge_range(3, start_col, 3, start_col+2, f"{kpi.upper()} (YTD)", f_kpi_title)
        ws.merge_range(4, start_col, 5, start_col+2, row_data['Act YTD'], f_kpi_val)
        
        yoy_v = row_data.get('YTD YoY %', 0) 
        is_cost_kpi = kpi in COST_METRICS
        
        if abs(yoy_v) > 9.99:
            yoy_txt = "n.m. YoY Growth"
            f_kpi_style = f(font_size=10, font_color=SLATE, bg_color=WHITE, align='center', bottom=1, left=1, right=1)
        else:
            if is_cost_kpi:
                icon = '▼' if yoy_v <= 0 else '▲' 
                color = GREEN_FG if yoy_v <= 0 else RED_FG
            else:
                icon = '▲' if yoy_v >= 0 else '▼'
                color = GREEN_FG if yoy_v >= 0 else RED_FG
            yoy_txt = f"{icon} {abs(yoy_v)*100:.1f}% vs LY"
            f_kpi_style = f(font_size=10, font_color=color, bold=True, bg_color=WHITE, align='center', bottom=1, left=1, right=1)
            
        ws.merge_range(6, start_col, 6, start_col+2, yoy_txt, f_kpi_style)
        start_col += 3

    # 3. Full-Width Inferences Block
    excel_inf_text = "\n\n".join([f"• {k.upper()}: {v}" for k, v in inferences.items()])
    ws.merge_range('B9:Q9', "AI PERFORMANCE COMMENTARY & KEY INFERENCES", f_inf_title)
    ws.set_row(8, 25)
    ws.merge_range('B10:Q13', excel_inf_text, f_inf_body)

    # 4. Master Grid (Row 15 onwards)
    super_headers = [
        (2, 4, f"1. Period vs LY ({meta['current_month']})", "Latest closed month vs exact same month last year."),
        (5, 7, "2. YTD vs LY", "Cumulative Year-to-Date performance vs LY."),
        (8, 9, "3. Period vs AOP", "Latest month vs Annual Operating Plan target."),
        (10, 11, "4. YTD vs AOP", "YTD performance against AOP target."),
        (12, 14, f"5. {meta['quarter']} vs BM", "Current full quarter Actuals vs Long-Range Business Model."),
        (15, 16, "6. YTD vs BM", "YTD progress vs multi-year Business Model trajectory.")
    ]
    for c_start, c_end, txt, hover in super_headers:
        ws.merge_range(15, c_start, 15, c_end, txt, f_tbl_super)
        ws.write_comment(15, c_start, hover, {'width': 220, 'height': 40}) 
    ws.set_row(15, 25)

    headers = [
        "Metric", "Actuals", "LY", "YoY %", "Act YTD", "LY YTD", "YoY %",
        "AOP", "vs AOP %", "AOP YTD", "vs AOP %",
        "Act Qtr", "BM Qtr", "vs BM %", "BM YTD", "vs BM %"
    ]
    for i, h in enumerate(headers): ws.write(16, i+1, h, f_tbl_hdr)
    ws.set_row(16, 30)

    pct_col_indices = {3, 6, 8, 10, 13, 15}  
    
    master_end_row = 17
    for r_idx, row in df.iterrows():
        excel_row = r_idx + 17
        master_end_row = excel_row
        is_cost = row['Metric'] in COST_METRICS
        is_alt  = r_idx % 2 != 0 
        
        met_fmt = f_tbl_met_a if is_alt else f_tbl_met_w
        num_fmt = f_tbl_num_a if is_alt else f_tbl_num_w
        
        ws.write(excel_row, 1, row['Metric'], met_fmt)
        ws.set_row(excel_row, 22)
        
        for c_idx, col_name in enumerate(df.columns[1:]): 
            cell_val = row[col_name]  
            cell_col = c_idx + 2
            if c_idx + 1 in pct_col_indices:
                fmt_to_use = get_var_fmt(cell_val, is_cost)
                if fmt_to_use == 'nm':
                    ws.write(excel_row, cell_col, "n.m.", f_nm)
                else:
                    ws.write(excel_row, cell_col, cell_val, fmt_to_use)
            else:
                ws.write(excel_row, cell_col, cell_val, num_fmt)

    # 5. Embedded Charts (Right Side Stack)
    hidden_start_col = 35
    ws.set_column(hidden_start_col, hidden_start_col+5, None, None, {'hidden': 1})
    def get_safe_val(metric_name, col_name):
        res = df[df['Metric'] == metric_name][col_name]
        return res.values[0] if not res.empty else 0

    # Chart 1: YTD Performance vs Plan
    chart1_metrics = ['Revenue', 'Gross Profit', 'EBITDA', 'PAT']
    ws.write(1, hidden_start_col, 'Metric'); ws.write(1, hidden_start_col+1, 'Actuals'); ws.write(1, hidden_start_col+2, 'AOP Target')
    for i, m in enumerate(chart1_metrics):
        r = i + 2
        ws.write(r, hidden_start_col, m)
        ws.write(r, hidden_start_col+1, get_safe_val(m, 'Act YTD'))
        ws.write(r, hidden_start_col+2, get_safe_val(m, 'AOP YTD'))

    bar_chart = wb.add_chart({'type': 'column'})
    bar_chart.add_series({
        'name': 'Actuals YTD',
        'categories': ['Executive Dashboard', 2, hidden_start_col, 5, hidden_start_col],
        'values':     ['Executive Dashboard', 2, hidden_start_col+1, 5, hidden_start_col+1],
        'fill':       {'color': NAVY}
    })
    bar_chart.add_series({
        'name': 'AOP Target',
        'categories': ['Executive Dashboard', 2, hidden_start_col, 5, hidden_start_col],
        'values':     ['Executive Dashboard', 2, hidden_start_col+2, 5, hidden_start_col+2],
        'fill':       {'color': ORANGE}
    })
    bar_chart.set_title({'name': 'YTD Performance vs Operating Plan', 'name_font': {'size': 12, 'color': NAVY}})
    bar_chart.set_chartarea({'border': {'none': True}, 'fill': {'color': WHITE}})
    bar_chart.set_legend({'position': 'bottom'})
    bar_chart.set_y_axis({'major_gridlines': {'visible': False}})
    bar_chart.show_hidden_data()
    ws.insert_chart('T4', bar_chart, {'x_scale': 1.15, 'y_scale': 1.05})

    # Chart 2: Margin % Comparison 
    rev_act = get_safe_val('Revenue', 'Act YTD') or 1
    rev_aop = get_safe_val('Revenue', 'AOP YTD') or 1
    margin_metrics = ['Gross Profit', 'EBITDA', 'PAT']
    ws.write(8, hidden_start_col, 'Margin %'); ws.write(8, hidden_start_col+1, 'Act Margin'); ws.write(8, hidden_start_col+2, 'AOP Margin')
    for i, m in enumerate(margin_metrics):
        r = i + 9
        ws.write(r, hidden_start_col, m)
        ws.write(r, hidden_start_col+1, get_safe_val(m, 'Act YTD') / rev_act)
        ws.write(r, hidden_start_col+2, get_safe_val(m, 'AOP YTD') / rev_aop)

    margin_chart = wb.add_chart({'type': 'column'})
    margin_chart.add_series({
        'name': 'Actual Margin %',
        'categories': ['Executive Dashboard', 9, hidden_start_col, 11, hidden_start_col],
        'values':     ['Executive Dashboard', 9, hidden_start_col+1, 11, hidden_start_col+1],
        'fill':       {'color': GREEN_FG},
        'data_labels': {'value': True, 'num_format': '0.0%'}
    })
    margin_chart.add_series({
        'name': 'AOP Margin %',
        'categories': ['Executive Dashboard', 9, hidden_start_col, 11, hidden_start_col],
        'values':     ['Executive Dashboard', 9, hidden_start_col+2, 11, hidden_start_col+2],
        'fill':       {'color': SLATE}
    })
    margin_chart.set_title({'name': 'Margin Profile (Actual vs Plan)', 'name_font': {'size': 12, 'color': NAVY}})
    margin_chart.set_chartarea({'border': {'none': True}, 'fill': {'color': WHITE}})
    margin_chart.set_legend({'position': 'bottom'})
    margin_chart.set_y_axis({'major_gridlines': {'visible': False}, 'num_format': '0%'})
    margin_chart.show_hidden_data()
    ws.insert_chart('T19', margin_chart, {'x_scale': 1.15, 'y_scale': 1.05})

    # Chart 3: Cost Trajectory
    cost_metrics = ['COGS', 'Total Opex']
    for i, m in enumerate(cost_metrics):
        r = i + 14
        ws.write(r, hidden_start_col, m)
        ws.write(r, hidden_start_col+1, get_safe_val(m, 'Act YTD'))
        ws.write(r, hidden_start_col+2, get_safe_val(m, 'LY YTD'))

    cost_chart = wb.add_chart({'type': 'bar'})
    cost_chart.add_series({
        'name': 'Actuals YTD',
        'categories': ['Executive Dashboard', 14, hidden_start_col, 15, hidden_start_col],
        'values':     ['Executive Dashboard', 14, hidden_start_col+1, 15, hidden_start_col+1],
        'fill':       {'color': RED_FG}
    })
    cost_chart.add_series({
        'name': 'Last Year YTD',
        'categories': ['Executive Dashboard', 14, hidden_start_col, 15, hidden_start_col],
        'values':     ['Executive Dashboard', 14, hidden_start_col+2, 15, hidden_start_col+2],
        'fill':       {'color': SLATE}
    })
    cost_chart.set_title({'name': 'Cost Trajectory (YoY)', 'name_font': {'size': 12, 'color': NAVY}})
    cost_chart.set_chartarea({'border': {'none': True}, 'fill': {'color': WHITE}})
    cost_chart.set_legend({'position': 'bottom'})
    cost_chart.set_x_axis({'major_gridlines': {'visible': False}})
    cost_chart.show_hidden_data()
    ws.insert_chart('T34', cost_chart, {'x_scale': 1.15, 'y_scale': 0.95})

    # 6. RAG Scorecard & Variance Waterfall
    rag_start_row = master_end_row + 3
    ws.merge_range(rag_start_row, 1, rag_start_row, 10, "RAG HEALTH SCORECARD & PERFORMANCE VARIANCES", f_tbl_super)
    ws.merge_range(rag_start_row, 12, rag_start_row, 16, "VARIANCE WATERFALL (YTD)", f_tbl_super)
    
    rag_hdrs = ["Metric", f"Period vs LY\n({meta['current_month']})", "YTD vs LY", f"Period vs AOP\n({meta['current_month']})", "YTD vs AOP", f"QTR vs BM\n({meta['quarter']})", "YTD vs BM", "Overall Health", "Priority Action"]
    for i, h in enumerate(rag_hdrs): 
        ws.write(rag_start_row+1, 1+i, h, f_tbl_hdr)
        if i > 0 and i < 8: ws.set_column(1+i, 1+i, 11)

    ws.set_column(10, 10, 20) # Action col

    var_hdrs = ["Metric", "Act YTD", "AOP YTD", "Var (₹ Mn)", "What This Means"]
    for i, h in enumerate(var_hdrs): 
        ws.write(rag_start_row+1, 12+i, h, f_tbl_hdr)
    ws.set_column(16, 16, 35) # Explanation col
    
    ws.set_row(rag_start_row+1, 30)

    waterfall_notes = {
        'Revenue':      'Top-line vs plan. Sets the ceiling for downstream variances.',
        'Net Revenue':  'After discounts/rebates. Reflects pricing/mix vs plan.',
        'COGS':         'Direct cost efficiency. Favorable = lower unit costs.',
        'Gross Profit': 'Revenue quality after direct costs.',
        'Total Opex':   'Operating expense control. Favorable = under-spent.',
        'EBITDA':       'Operating cash earnings. Combines top line & discipline.',
        'D&A':          'Non-cash charge.',
        'EBIT':         'Post-D&A operating profit.',
        'Interest':     'Finance cost vs plan. Favorable = lower debt/rates.',
        'PBT':          'Pre-tax profitability.',
        'PAT':          'Bottom-line profit after tax. Value-creation metric.',
    }

    curr_row = rag_start_row + 2
    for r_idx, row in df.iterrows():
        metric = row['Metric']
        is_cost = metric in COST_METRICS
        is_key = metric in KEY_METRICS
        
        # RAG Logic
        variances = [row['YoY %'], row['YTD YoY %'], row['vs AOP %'], row['YTD vs AOP %'], row['vs BM Qtr %'], row['YTD vs BM %']]
        def score(v):
            pos_good = not is_cost
            if (v > 0.01 and pos_good) or (v < -0.01 and is_cost): return 2
            elif (v < -0.01 and pos_good) or (v > 0.01 and is_cost): return 0
            else: return 1
        scores = [score(v) for v in variances]
        avg_score = sum(scores) / len(scores)
        
        if avg_score >= 1.6: ov_fmt, ov_txt = f(font_size=10, bold=True, bg_color=GREEN_FG, font_color=WHITE, align='center', border=1), 'ON TRACK'
        elif avg_score >= 1.0: ov_fmt, ov_txt = f(font_size=10, bold=True, bg_color=AMBER_FG, font_color=WHITE, align='center', border=1), 'MONITOR'
        else: ov_fmt, ov_txt = f(font_size=10, bold=True, bg_color=RED_FG, font_color=WHITE, align='center', border=1), 'AT RISK'
        
        view_names = ['Period LY', 'YTD LY', 'Period AOP', 'YTD AOP', 'QTR BM', 'YTD BM']
        miss_views = [vn for vn, vs in zip(view_names, scores) if vs == 0]
        action_txt = f'Review: {", ".join(miss_views[:2])}' if miss_views else 'No action needed'
        f_action = f(font_size=9, text_wrap=True, border=1, border_color=BORDER, valign='top', font_color=RED_FG if miss_views else GREEN_FG)

        ws.write(curr_row, 1, metric, f_tbl_met_w if is_key else f(font_size=11, font_color=SLATE, bg_color=WHITE, border=1, border_color=BORDER, indent=1))
        for ci, v in enumerate(variances, start=2):
            rf, rv = rag_fmt(v, is_cost)
            ws.write(curr_row, ci, rv, rf)
        ws.write(curr_row, 8, ov_txt, ov_fmt)
        ws.write(curr_row, 9, action_txt, f_action)

        # Variance Logic
        act_ytd = row['Act YTD']
        aop_ytd = row['AOP YTD']
        var_abs = act_ytd - aop_ytd
        fav_var = -var_abs if is_cost else var_abs
        
        f_var = f(font_size=10, num_format='+#,##0;-#,##0', align='right', bg_color=GREEN_BG if fav_var>0 else (RED_BG if fav_var<0 else WHITE), font_color=GREEN_FG if fav_var>0 else (RED_FG if fav_var<0 else NAVY), bold=True, border=1, border_color=BORDER)
        note = waterfall_notes.get(metric, '')
        if abs(var_abs) > 50: note += f' — ₹{abs(var_abs):,.0f} Mn {"favorable" if fav_var > 0 else "unfavorable"} variance.'
        
        ws.write(curr_row, 12, metric, f_tbl_met_w if is_key else f(font_size=11, font_color=SLATE, bg_color=WHITE, border=1, border_color=BORDER, indent=1))
        ws.write(curr_row, 13, act_ytd, f_tbl_num_w)
        ws.write(curr_row, 14, aop_ytd, f_tbl_num_w)
        ws.write(curr_row, 15, var_abs, f_var)
        ws.write(curr_row, 16, note, f(font_size=10, text_wrap=True, border=1, border_color=BORDER, valign='top', font_color=SLATE))
        
        ws.set_row(curr_row, 22)
        curr_row += 1

    # 7. Monthly Trends (Bottom Grid)
    trend_start = curr_row + 3
    df_mis_raw = meta['_df_mis']
    mis_dates = meta['_mis_act_dates']
    aop_dates = meta['_aop_dates_raw']
    df_aop_raw = meta['_df_aop_raw']
    mis_py_dates = meta['_mis_py_dates']

    sorted_act_months = sorted(mis_dates.items(), key=lambda x: x[1])
    n_months = len(sorted_act_months)
    
    ws.merge_range(trend_start, 1, trend_start, 1 + (n_months * 2), "MONTHLY TRENDS — ACTUALS VS AOP & LAST YEAR", f_tbl_super)
    ws.set_row(trend_start, 25)
    
    f_tr_month = f(font_size=10, bold=True, bg_color=SURFACE, font_color=NAVY, align='center', border=1, border_color=BORDER)
    ws.write(trend_start+1, 1, 'Metric', f_tr_month)
    for mi, (col, dt) in enumerate(sorted_act_months):
        base_ci = 2 + mi * 2
        ws.merge_range(trend_start+1, base_ci, trend_start+1, base_ci + 1, dt.strftime('%b-%y'), f_tr_month)
        ws.write(trend_start+2, base_ci, '₹ Mn', f_tr_month)
        ws.write(trend_start+2, base_ci + 1, 'MoM %', f_tr_month)
    ws.write(trend_start+2, 1, '', f_tr_month)
    
    t_row = trend_start + 3
    for metric in ['Revenue', 'Gross Profit', 'EBITDA', 'PAT']:
        is_cost = metric in COST_METRICS
        ws.write(t_row, 1, metric, f_tbl_met_w)
        prev_val = None
        for mi, (col, dt) in enumerate(sorted_act_months):
            base_ci = 2 + mi * 2
            cur_val = val(df_mis_raw, metric, col)
            ws.write(t_row, base_ci, cur_val, f_tbl_num_w)
            if prev_val is not None and prev_val != 0:
                mom = (cur_val - prev_val) / abs(prev_val)
                fmt_to_use = get_var_fmt(mom, is_cost)
                if fmt_to_use == 'nm':
                    ws.write(t_row, base_ci + 1, "n.m.", f_nm)
                else:
                    ws.write(t_row, base_ci + 1, mom, fmt_to_use)
            else:
                ws.write(t_row, base_ci + 1, '—', f_flat)
            prev_val = cur_val
        ws.set_row(t_row, 20); t_row += 1

        # AOP target row
        ws.write(t_row, 1, '  AOP Target', f(font_size=10, italic=True, font_color=ORANGE, bg_color=SURFACE, border=1, border_color=BORDER))
        for mi, (col, dt) in enumerate(sorted_act_months):
            base_ci = 2 + mi * 2
            aop_col = get_col(aop_dates, dt)
            aop_v = val(df_aop_raw, metric, aop_col) if aop_col else 0
            ws.write(t_row, base_ci, aop_v, f(font_size=10, num_format='#,##0', align='right', bg_color=SURFACE, font_color=ORANGE, border=1, border_color=BORDER, italic=True))
            
            act_v = val(df_mis_raw, metric, col)
            dev = pct_change(act_v, aop_v) if aop_v != 0 else 0
            fmt_to_use = get_var_fmt(dev, is_cost)
            if fmt_to_use == 'nm':
                ws.write(t_row, base_ci + 1, "n.m.", f_nm)
            else:
                ws.write(t_row, base_ci + 1, dev, fmt_to_use)
        ws.set_row(t_row, 18); t_row += 1

        # LY target row
        ws.write(t_row, 1, '  LY Actuals', f(font_size=10, italic=True, font_color=SLATE, bg_color=WHITE, border=1, border_color=BORDER))
        for mi, (col, dt) in enumerate(sorted_act_months):
            base_ci = 2 + mi * 2
            ly_col = get_col(mis_py_dates, dt - relativedelta(years=1))
            ly_v = val(df_mis_raw, metric, ly_col) if ly_col else 0
            ws.write(t_row, base_ci, ly_v, f(font_size=10, num_format='#,##0', align='right', italic=True, font_color=SLATE, border=1, border_color=BORDER))
            ws.write(t_row, base_ci + 1, '', f(border=1, border_color=BORDER))
        ws.set_row(t_row, 18); t_row += 2

    writer.close()
    return output

# ══════════════════════════════════════════════════════════════════════════════
# HTML TEMPLATE  (Exact Original Template Restored)
# ══════════════════════════════════════════════════════════════════════════════
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>IC Management Dashboard — __FY__ · Blume Ventures</title>
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Mono:wght@400;500&family=Inter:wght@400;500;600&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
:root{
  --blume-orange:#E84E1B;--blume-orange-mid:#F26C3A;--blume-orange-pale:#FDF0EB;--blume-orange-light:#FAD9CC;
  --blume-black:#0F0F0F;--blume-dark:#1C1C1C;--blume-ink:#2E2E2E;--blume-slate:#5A5A5A;
  --blume-muted:#8C8C8C;--blume-rule:#E0DDD8;--blume-surface:#F5F3F0;--blume-white:#FDFCFA;
  --green:#1A7A4A;--green-bg:#E8F5EE;--red:#C0392B;--red-bg:#FCECEA;--amber:#B45309;--amber-bg:#FEF3C7;
}
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
body{background:var(--blume-white);color:var(--blume-ink);font-family:'Inter',sans-serif;font-size:14px;line-height:1.6}
.page{max-width:1600px;margin:0 auto;padding:0 36px 64px}
/* HEADER */
.header{display:flex;align-items:flex-end;justify-content:space-between;padding:40px 0 28px;border-bottom:2px solid var(--blume-black);margin-bottom:36px;gap:20px;flex-wrap:wrap}
.brand-eyebrow{display:flex;align-items:center;gap:10px;font-family:'DM Mono',monospace;font-size:11px;letter-spacing:.14em;text-transform:uppercase;color:var(--blume-orange);margin-bottom:10px}
.brand-eyebrow .dot{width:8px;height:8px;border-radius:50%;background:var(--blume-orange)}
.header h1{font-family:'Syne',sans-serif;font-size:36px;font-weight:800;letter-spacing:-.03em;color:var(--blume-black);line-height:1.05}
.header h1 .accent{color:var(--blume-orange)}
.header-right{display:flex;flex-direction:column;align-items:flex-end;gap:10px}
.meta-row{display:flex;gap:8px;flex-wrap:wrap;justify-content:flex-end}
.meta-chip{background:var(--blume-surface);border:1px solid var(--blume-rule);border-radius:4px;padding:5px 12px;font-family:'DM Mono',monospace;font-size:11px;color:var(--blume-slate);white-space:nowrap}
.meta-chip strong{color:var(--blume-black);font-weight:500}
.status-live{display:inline-flex;align-items:center;gap:6px;font-family:'DM Mono',monospace;font-size:11px;color:var(--green);letter-spacing:.05em}
.status-live::before{content:'';width:6px;height:6px;border-radius:50%;background:var(--green);animation:blink 2s ease-in-out infinite}
@keyframes blink{0%,100%{opacity:1}50%{opacity:.3}}
/* TABS */
.nav-tabs{display:flex;gap:0;border-bottom:1.5px solid var(--blume-rule);margin-bottom:36px;overflow-x:auto}
.tab-btn{background:none;border:none;border-bottom:2.5px solid transparent;margin-bottom:-1.5px;cursor:pointer;padding:12px 22px;font-family:'Inter',sans-serif;font-size:13px;font-weight:500;color:var(--blume-muted);letter-spacing:.01em;transition:all .18s;white-space:nowrap}
.tab-btn:hover{color:var(--blume-ink)}
.tab-btn.active{color:var(--blume-orange);border-bottom-color:var(--blume-orange);font-weight:600}
/* PANELS */
.panel{display:none}.panel.active{display:block;animation:fadeUp .25s ease}
@keyframes fadeUp{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:translateY(0)}}
/* SECTION LABEL */
.section-label{display:flex;align-items:center;gap:12px;font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.2em;text-transform:uppercase;color:var(--blume-muted);margin-bottom:18px}
.section-label::after{content:'';flex:1;height:1px;background:var(--blume-rule)}
/* KPI GRID */
.kpi-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:36px}
@media(max-width:1100px){.kpi-grid{grid-template-columns:repeat(2,1fr)}}
.kpi-card{background:var(--blume-white);border:1.5px solid var(--blume-rule);border-radius:8px;padding:22px 24px 20px;position:relative;overflow:hidden;transition:border-color .2s,transform .2s}
.kpi-card:hover{border-color:var(--blume-orange);transform:translateY(-2px)}
.kpi-card.primary{background:var(--blume-black);border-color:var(--blume-black)}
.kpi-card.primary .kpi-label{color:rgba(255,255,255,.45)}.kpi-card.primary .kpi-value{color:#fff}.kpi-card.primary .kpi-sub{color:rgba(255,255,255,.4)}.kpi-card.primary .kpi-delta{filter:brightness(1.2)}
.kpi-card .orange-bar{position:absolute;top:0;left:0;right:0;height:3px;background:var(--blume-orange)}
.kpi-label{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.12em;text-transform:uppercase;color:var(--blume-muted);margin-bottom:14px}
.kpi-value{font-family:'Syne',sans-serif;font-size:30px;font-weight:700;letter-spacing:-.04em;color:var(--blume-black);line-height:1;margin-bottom:12px}
.kpi-value .unit{font-size:14px;font-weight:400;color:var(--blume-muted);margin-right:1px;letter-spacing:0}
.kpi-footer{display:flex;align-items:center;justify-content:space-between;gap:8px}
.kpi-sub{font-size:11px;color:var(--blume-muted)}
.kpi-delta{display:inline-flex;align-items:center;gap:4px;font-family:'DM Mono',monospace;font-size:12px;font-weight:500;padding:4px 10px;border-radius:4px}
.kpi-delta.pos{background:var(--green-bg);color:var(--green)}.kpi-delta.neg{background:var(--red-bg);color:var(--red)}.kpi-delta.neu{background:var(--amber-bg);color:var(--amber)}
/* CHART GRIDS */
.chart-grid-2{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:36px}
.chart-grid-3{display:grid;grid-template-columns:2fr 1fr;gap:20px;margin-bottom:36px}
@media(max-width:1100px){.chart-grid-2,.chart-grid-3{grid-template-columns:1fr}}
.chart-card{background:var(--blume-white);border:1.5px solid var(--blume-rule);border-radius:8px;padding:22px 24px}
.chart-title{font-family:'Syne',sans-serif;font-size:15px;font-weight:600;color:var(--blume-black);margin-bottom:3px}
.chart-sub{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.1em;text-transform:uppercase;color:var(--blume-muted);margin-bottom:18px}
.chart-wrap{position:relative;height:230px}.chart-wrap.tall{height:290px}
/* SCORECARD */
.scorecard-grid{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;margin-bottom:36px}
@media(max-width:1100px){.scorecard-grid{grid-template-columns:repeat(3,1fr)}}
.sc-item{background:var(--blume-surface);border:1px solid var(--blume-rule);border-radius:8px;padding:16px}
.sc-metric{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.1em;text-transform:uppercase;color:var(--blume-muted);margin-bottom:8px}
.sc-yoy{font-family:'Syne',sans-serif;font-size:24px;font-weight:700;letter-spacing:-.03em;margin-bottom:4px}
.sc-yoy.pos{color:var(--green)}.sc-yoy.neg{color:var(--red)}.sc-yoy.neu{color:var(--amber)}
.sc-aop{font-size:12px;color:var(--blume-muted)}.sc-aop span{font-family:'DM Mono',monospace;color:var(--blume-slate)}
.sc-bar{height:2px;background:var(--blume-rule);border-radius:2px;margin-top:10px;overflow:hidden}
.sc-bar-fill{height:100%;border-radius:2px}
/* TABLES */
.table-card{background:var(--blume-white);border:1.5px solid var(--blume-rule);border-radius:8px;overflow:hidden;margin-bottom:36px}
.table-hdr{padding:18px 24px;border-bottom:1.5px solid var(--blume-rule);display:flex;align-items:center;justify-content:space-between;background:var(--blume-surface)}
.table-title{font-family:'Syne',sans-serif;font-size:15px;font-weight:600;color:var(--blume-black)}
.table-badge{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.1em;text-transform:uppercase;color:var(--blume-orange);background:var(--blume-orange-pale);border:1px solid var(--blume-orange-light);padding:4px 12px;border-radius:4px}
table{width:100%;border-collapse:collapse}
thead th{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.1em;text-transform:uppercase;color:var(--blume-muted);padding:11px 16px;text-align:right;background:var(--blume-surface);border-bottom:1px solid var(--blume-rule);white-space:nowrap}
thead th:first-child{text-align:left}
tbody tr{border-bottom:1px solid #EDEBE7;transition:background .12s}
tbody tr:hover{background:#FAF9F7}
tbody tr:last-child{border-bottom:none}
tbody td{padding:12px 16px;text-align:right;font-family:'DM Mono',monospace;font-size:12px;color:var(--blume-slate);white-space:nowrap}
tbody td:first-child{text-align:left;font-family:'Inter',sans-serif;font-size:13px;font-weight:500;color:var(--blume-black)}
.row-key{background:var(--blume-orange-pale)!important}
.row-key td{color:var(--blume-ink)!important}
.row-key td:first-child{color:var(--blume-orange)!important;font-family:'Syne',sans-serif!important;font-weight:700!important;font-size:13px!important}
.col-grp-a{background:rgba(232,78,27,.06)!important;color:var(--blume-orange)!important;border-bottom:2px solid var(--blume-orange)!important}
.col-grp-b{background:rgba(232,78,27,.03)!important;color:var(--blume-orange-mid)!important;border-bottom:2px solid var(--blume-orange-light)!important}
.col-grp-c{background:rgba(26,122,74,.05)!important;color:var(--green)!important;border-bottom:2px solid #9ED4B6!important}
.col-grp-d{background:rgba(26,122,74,.02)!important;color:var(--green)!important;border-bottom:2px solid #C8E8D6!important}
.col-grp-e{background:rgba(15,15,15,.04)!important;color:var(--blume-slate)!important;border-bottom:2px solid var(--blume-rule)!important}
.col-grp-f{background:rgba(15,15,15,.02)!important;color:var(--blume-muted)!important;border-bottom:2px solid #EDEBE7!important}
/* PILLS & TAGS */
.pct-pill{display:inline-flex;align-items:center;gap:3px;padding:3px 9px;border-radius:4px;font-size:11px;font-weight:500;font-family:'DM Mono',monospace;letter-spacing:.02em}
.pct-pos{background:var(--green-bg);color:var(--green)}.pct-neg{background:var(--red-bg);color:var(--red)}.pct-neu{background:var(--amber-bg);color:var(--amber)}
.beat-tag{display:inline-block;padding:3px 9px;border-radius:4px;font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.08em;text-transform:uppercase;font-weight:600}
.beat-beat{background:var(--green-bg);color:var(--green)}.beat-miss{background:var(--red-bg);color:var(--red)}.beat-plan{background:var(--amber-bg);color:var(--amber)}
/* INFERENCE BLOCKS */
.inference-banner{background:var(--blume-surface);border:1.5px solid var(--blume-rule);border-left:4px solid var(--blume-orange);border-radius:0 8px 8px 0;padding:16px 20px;margin-bottom:36px;display:flex;flex-direction:column;gap:6px}
.inference-banner.green{border-left-color:var(--green)}.inference-banner.red{border-left-color:var(--red)}.inference-banner.amber{border-left-color:var(--amber)}
.inf-eyebrow{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.18em;text-transform:uppercase;color:var(--blume-muted);margin-bottom:2px}
.inf-headline{font-family:'Syne',sans-serif;font-size:17px;font-weight:700;color:var(--blume-black);line-height:1.3;margin-bottom:4px}
.inf-bullets{display:flex;flex-wrap:wrap;gap:8px;margin-top:4px}
.inf-bullet{display:inline-flex;align-items:center;gap:6px;font-size:13px;color:var(--blume-slate);background:var(--blume-white);border:1px solid var(--blume-rule);border-radius:4px;padding:5px 12px;font-family:'Inter',sans-serif}
.inf-bullet strong{color:var(--blume-black);font-weight:600}
.inf-bullet .tag{font-family:'DM Mono',monospace;font-size:11px;font-weight:500;padding:2px 7px;border-radius:3px}
.tag-pos{background:var(--green-bg);color:var(--green)}.tag-neg{background:var(--red-bg);color:var(--red)}.tag-neu{background:var(--amber-bg);color:var(--amber)}
.inf-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:36px}
@media(max-width:1100px){.inf-grid{grid-template-columns:1fr}}
.inf-card{background:var(--blume-white);border:1.5px solid var(--blume-rule);border-radius:8px;padding:16px 18px}
.inf-card-label{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.14em;text-transform:uppercase;color:var(--blume-muted);margin-bottom:8px}
.inf-card-value{font-family:'Syne',sans-serif;font-size:22px;font-weight:700;letter-spacing:-.03em;color:var(--blume-black);margin-bottom:4px}
.inf-card-sub{font-size:12px;color:var(--blume-muted);line-height:1.5}
.inf-card-sub strong{color:var(--blume-ink)}
.chart-inference{margin-top:14px;padding:10px 14px;background:var(--blume-surface);border-radius:6px;border:1px solid var(--blume-rule);font-size:12px;color:var(--blume-slate);line-height:1.6;font-family:'Inter',sans-serif}
.chart-inference strong{color:var(--blume-black)}.chart-inference .hi{color:var(--blume-orange);font-weight:600}.chart-inference .ok{color:var(--green);font-weight:600}.chart-inference .wr{color:var(--red);font-weight:600}
/* FOOTER */
.dash-footer{padding:24px 0;border-top:1.5px solid var(--blume-rule);display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:14px;margin-top:12px}
.footer-brand{display:flex;align-items:center;gap:10px}
.footer-logo{width:28px;height:28px;background:var(--blume-orange);border-radius:4px;display:flex;align-items:center;justify-content:center;font-family:'Syne',sans-serif;font-size:14px;font-weight:800;color:#fff}
.footer-text{font-family:'DM Mono',monospace;font-size:10px;letter-spacing:.08em;color:var(--blume-muted)}
.footer-legend{display:flex;gap:18px;align-items:center;flex-wrap:wrap}
.legend-item{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--blume-muted);font-family:'DM Mono',monospace}
.legend-dot{width:8px;height:8px;border-radius:2px}
::-webkit-scrollbar{width:4px;height:4px}::-webkit-scrollbar-track{background:transparent}::-webkit-scrollbar-thumb{background:var(--blume-rule);border-radius:2px}
</style>
</head>
<body>
<div class="page">

<header class="header">
  <div>
    <div class="brand-eyebrow"><span class="dot"></span>Blume Ventures · IC Finance · Internal Use Only</div>
    <h1>Management <span class="accent">Dashboard</span><br>__FY__ Performance</h1>
  </div>
  <div class="header-right">
    <div class="status-live">Live Data</div>
    <div class="meta-row">
      <div class="meta-chip">Period <strong>__CURRENT_MONTH__</strong></div>
      <div class="meta-chip">Currency <strong>INR Mn (₹)</strong></div>
      <div class="meta-chip">FY <strong>__FY_LONG__</strong></div>
      <div class="meta-chip">Company <strong>__COMPANY__</strong></div>
    </div>
  </div>
</header>

<nav class="nav-tabs">
  <button class="tab-btn active" onclick="showTab('kpi',this)">KPI Overview</button>
  <button class="tab-btn" onclick="showTab('full',this)">Full Dashboard</button>
  <button class="tab-btn" onclick="showTab('period',this)">Period vs LY</button>
  <button class="tab-btn" onclick="showTab('aop',this)">YTD vs AOP</button>
  <button class="tab-btn" onclick="showTab('bm',this)">YTD vs BM</button>
</nav>

<div id="panel-kpi" class="panel active">
  <div class="section-label">Key performance indicators — __FY__ YTD &nbsp;·&nbsp; All values in INR Million (₹ Mn)</div>
  <div id="inf-kpi-banner" class="inference-banner"></div>
  <div class="kpi-grid" id="kpi-grid"></div>
  <div class="chart-grid-3">
    <div class="chart-card">
      <div class="chart-title">P&amp;L Summary — Actuals vs AOP vs LY</div>
      <div class="chart-sub">YTD · INR Mn</div>
      <div class="chart-wrap tall"><canvas id="chart-pl"></canvas></div>
      <div class="chart-inference" id="inf-pl"></div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Margin Profile</div>
      <div class="chart-sub">Actuals vs AOP · YTD %</div>
      <div class="chart-wrap tall"><canvas id="chart-margin"></canvas></div>
      <div class="chart-inference" id="inf-margin"></div>
    </div>
  </div>
  <div class="section-label">YoY variance scorecard</div>
  <div class="scorecard-grid" id="scorecard-grid"></div>
  <div class="inf-grid" id="inf-margin-cards"></div>
  <div class="chart-grid-2">
    <div class="chart-card">
      <div class="chart-title">Variance vs AOP — YTD</div>
      <div class="chart-sub">% beat / miss by metric</div>
      <div class="chart-wrap"><canvas id="chart-aop-var"></canvas></div>
      <div class="chart-inference" id="inf-aop-var"></div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Variance vs Business Model — YTD</div>
      <div class="chart-sub">% beat / miss by metric</div>
      <div class="chart-wrap"><canvas id="chart-bm-var"></canvas></div>
      <div class="chart-inference" id="inf-bm-var"></div>
    </div>
  </div>
</div>

<div id="panel-full" class="panel">
  <div class="section-label">Consolidated P&amp;L — all 6 views</div>
  <div class="table-card">
    <div class="table-hdr">
      <div class="table-title">IC Dashboard · All Views</div>
      <div class="table-badge">__FY__ YTD · __CURRENT_MONTH__</div>
    </div>
    <div style="overflow-x:auto"><table>
      <thead>
        <tr>
          <th style="min-width:150px;background:var(--blume-surface);border-bottom:1.5px solid var(--blume-rule)"></th>
          <th colspan="3" class="col-grp-a">▌ View 1 — Period vs LY</th>
          <th colspan="3" class="col-grp-b">▌ View 2 — YTD vs LY</th>
          <th colspan="2" class="col-grp-c">▌ View 3 — Period vs AOP</th>
          <th colspan="2" class="col-grp-d">▌ View 4 — YTD vs AOP</th>
          <th colspan="3" class="col-grp-e">▌ View 5 — Quarter vs BM</th>
          <th colspan="2" class="col-grp-f">▌ View 6 — YTD vs BM</th>
        </tr>
        <tr>
          <th>Metric</th>
          <th>Act Period</th><th>LY Period</th><th>YoY %</th>
          <th>Act YTD</th><th>LY YTD</th><th>YTD YoY %</th>
          <th>AOP Period</th><th>vs AOP %</th>
          <th>AOP YTD</th><th>YTD vs AOP %</th>
          <th>Act QTR</th><th>BM QTR</th><th>vs BM %</th>
          <th>BM YTD</th><th>YTD vs BM %</th>
        </tr>
      </thead>
      <tbody id="tbody-full"></tbody>
    </table></div>
  </div>
</div>

<div id="panel-period" class="panel">
  <div class="section-label">Period performance — __CURRENT_MONTH__</div>
  <div class="inference-banner" id="inf-period-banner"></div>
  <div class="chart-grid-2" style="margin-bottom:24px">
    <div class="chart-card">
      <div class="chart-title">Period Actuals vs LY</div>
      <div class="chart-sub">INR Mn · All metrics</div>
      <div class="chart-wrap tall"><canvas id="chart-period-bar"></canvas></div>
      <div class="chart-inference" id="inf-period-bar"></div>
    </div>
    <div class="chart-card">
      <div class="chart-title">YoY Growth Rate</div>
      <div class="chart-sub">% change · Period vs LY</div>
      <div class="chart-wrap tall"><canvas id="chart-period-pct"></canvas></div>
      <div class="chart-inference" id="inf-period-pct"></div>
    </div>
  </div>
  <div class="table-card">
    <div class="table-hdr"><div class="table-title">Period vs LY Detail</div><div class="table-badge">__CURRENT_MONTH__</div></div>
    <table><thead><tr><th>Metric</th><th>Actuals Period</th><th>LY Period</th><th>Variance (₹ Mn)</th><th>YoY %</th></tr></thead>
    <tbody id="tbody-period"></tbody></table>
  </div>
</div>

<div id="panel-aop" class="panel">
  <div class="section-label">YTD performance vs annual operating plan</div>
  <div class="inference-banner" id="inf-aop-banner"></div>
  <div class="chart-grid-2" style="margin-bottom:24px">
    <div class="chart-card">
      <div class="chart-title">YTD Actuals vs AOP</div>
      <div class="chart-sub">INR Mn · All metrics</div>
      <div class="chart-wrap tall"><canvas id="chart-aop-bar"></canvas></div>
      <div class="chart-inference" id="inf-aop-bar"></div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Beat / Miss vs AOP</div>
      <div class="chart-sub">% variance · YTD</div>
      <div class="chart-wrap tall"><canvas id="chart-aop-pct"></canvas></div>
      <div class="chart-inference" id="inf-aop-pct"></div>
    </div>
  </div>
  <div class="table-card">
    <div class="table-hdr"><div class="table-title">YTD vs AOP Detail</div><div class="table-badge">YTD · __FY__</div></div>
    <table><thead><tr><th>Metric</th><th>Actuals YTD</th><th>AOP YTD</th><th>Variance (₹ Mn)</th><th>vs AOP %</th><th>Status</th></tr></thead>
    <tbody id="tbody-aop"></tbody></table>
  </div>
</div>

<div id="panel-bm" class="panel">
  <div class="section-label">YTD performance vs business model</div>
  <div class="inference-banner" id="inf-bm-banner"></div>
  <div class="chart-grid-2" style="margin-bottom:24px">
    <div class="chart-card">
      <div class="chart-title">YTD Actuals vs Business Model</div>
      <div class="chart-sub">INR Mn · All metrics</div>
      <div class="chart-wrap tall"><canvas id="chart-bm-bar"></canvas></div>
      <div class="chart-inference" id="inf-bm-bar"></div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Beat / Miss vs BM</div>
      <div class="chart-sub">% variance · YTD</div>
      <div class="chart-wrap tall"><canvas id="chart-bm-pct"></canvas></div>
      <div class="chart-inference" id="inf-bm-pct"></div>
    </div>
  </div>
  <div class="table-card">
    <div class="table-hdr"><div class="table-title">YTD vs Business Model Detail</div><div class="table-badge">YTD · __FY__</div></div>
    <table><thead><tr><th>Metric</th><th>Actuals YTD</th><th>BM YTD</th><th>Actuals QTR</th><th>BM QTR</th><th>vs BM %</th></tr></thead>
    <tbody id="tbody-bm"></tbody></table>
  </div>
</div>

<footer class="dash-footer">
  <div class="footer-brand">
    <div class="footer-logo">B</div>
    <div class="footer-text">Generated __GEN_TIME__ · CONFIDENTIAL · FOR INTERNAL USE ONLY<br>Blume Ventures · IC Finance · __COMPANY__ · __FY__</div>
  </div>
  <div class="footer-legend">
    <div class="legend-item"><div class="legend-dot" style="background:var(--green)"></div>Favourable</div>
    <div class="legend-item"><div class="legend-dot" style="background:var(--red)"></div>Unfavourable</div>
    <div class="legend-item"><div class="legend-dot" style="background:var(--amber)"></div>On plan</div>
    <div class="legend-item"><div class="legend-dot" style="background:var(--blume-muted)"></div>Cost lines: direction inverted</div>
  </div>
</footer>
</div>

<script>
const DATA = __DATA_JSON__;
const pct  = (a,b)=>b===0?0:(a-b)/Math.abs(b);
const fmtN = v=>v===0?'—':(v<0?'(':'')+'\u20B9'+Math.abs(v).toLocaleString('en-IN')+(v<0?')':'');
const fmtP = v => Math.abs(v)>9.99 ? 'n.m.' : (v>=0?'+':'')+Math.abs(v*100).toFixed(1)+'%';
const isGood=(v,c)=>c?v<-0.005:v>0.005;
const isBad =(v,c)=>c?v>0.005:v<-0.005;
const pClass=(v,c)=>Math.abs(v)>9.99?'pct-neu':(isGood(v,c)?'pct-pos':isBad(v,c)?'pct-neg':'pct-neu');
const dClass=(v,c)=>Math.abs(v)>9.99?'neu':(isGood(v,c)?'pos':isBad(v,c)?'neg':'neu');
const pill  =(v,c)=>`<span class="pct-pill ${pClass(v,c)}">${fmtP(v)}</span>`;
const beat  =(v,c)=>isGood(v,c)?'<span class="beat-tag beat-beat">Beat</span>':isBad(v,c)?'<span class="beat-tag beat-miss">Miss</span>':'<span class="beat-tag beat-plan">On plan</span>';
const get   = m=>DATA.find(d=>d.metric===m);
const CHART_M=['Revenue','Gross Profit','EBITDA','EBIT','PAT'];
const ALL_M=DATA.map(d=>d.metric);

function showTab(id,btn){
  document.querySelectorAll('.panel').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b=>b.classList.remove('active'));
  document.getElementById('panel-'+id).classList.add('active');btn.classList.add('active');
}

const ORANGE='#E84E1B',ORANGE2='rgba(232,78,27,.55)',SLATE='rgba(90,90,90,.55)',GREEN_C='rgba(26,122,74,.75)';
Chart.defaults.font.family="'DM Mono',monospace";Chart.defaults.font.size=11;Chart.defaults.color='#8C8C8C';
const GRID={color:'rgba(0,0,0,.05)',drawBorder:false},TICK={color:'#8C8C8C'};
const TIP={backgroundColor:'#1C1C1C',borderColor:'rgba(255,255,255,.08)',borderWidth:1,padding:12,cornerRadius:4,
  titleFont:{family:'Syne',size:13,weight:'600'},bodyFont:{family:'DM Mono',size:11},titleColor:'#fff',bodyColor:'rgba(255,255,255,.7)'};

/* KPI CARDS */
const KPI_MAP=[{key:'Revenue',primary:true},{key:'Gross Profit'},{key:'EBITDA'},{key:'PAT'},
               {key:'Net Revenue'},{key:'Total Opex'},{key:'EBIT'},{key:'PBT'}];
const kpiGrid=document.getElementById('kpi-grid');
KPI_MAP.forEach(({key,primary})=>{
  const d=get(key);if(!d)return;
  const yoy=pct(d.actYTD,d.lyYTD),cls=dClass(yoy,d.isCost);
  const vDisp=d.actYTD.toLocaleString('en-IN');
  kpiGrid.innerHTML+=`<div class="kpi-card${primary?' primary':''}">
    ${!primary?'<div class="orange-bar"></div>':''}
    <div class="kpi-label">${key}</div>
    <div class="kpi-value"><span class="unit">\u20B9</span>${vDisp}<span class="unit" style="font-size:13px;margin-left:4px">Mn</span></div>
    <div class="kpi-footer">
      <div class="kpi-sub">INR Million · vs LY YTD</div>
      <div class="kpi-delta ${cls}">${Math.abs(yoy)>9.99?'':(yoy>=0?'↑':'↓')} ${Math.abs(yoy)>9.99?'n.m.':Math.abs(yoy*100).toFixed(1)+'%'}</div>
    </div>
  </div>`;
});

/* SCORECARD */
const scGrid=document.getElementById('scorecard-grid');
CHART_M.forEach(m=>{
  const d=get(m);if(!d)return;
  const yoy=pct(d.actYTD,d.lyYTD),aopV=pct(d.actYTD,d.aopYTD),cls=dClass(yoy,d.isCost);
  const bw=Math.min(Math.abs(yoy)*400,100),bc=cls==='pos'?'var(--green)':cls==='neg'?'var(--red)':'var(--amber)';
  scGrid.innerHTML+=`<div class="sc-item">
    <div class="sc-metric">${m}</div>
    <div class="sc-yoy ${cls}">${Math.abs(yoy)>9.99?'n.m.':(yoy>=0?'+':'')+(yoy*100).toFixed(1)+'%'}</div>
    <div class="sc-aop">vs AOP <span>${Math.abs(aopV)>9.99?'n.m.':(aopV>=0?'+':'')+(aopV*100).toFixed(1)+'%'}</span></div>
    <div class="sc-bar"><div class="sc-bar-fill" style="width:${bw}%;background:${bc}"></div></div>
  </div>`;
});

/* CHART BUILDERS */
function mkBar(id,labels,datasets){
  new Chart(document.getElementById(id),{type:'bar',data:{labels,datasets},
    options:{responsive:true,maintainAspectRatio:false,
      plugins:{legend:{position:'bottom',labels:{boxWidth:10,padding:16,color:'#5A5A5A'}},tooltip:TIP},
      scales:{x:{grid:GRID,ticks:TICK},y:{grid:GRID,ticks:{...TICK,callback:v=>Math.abs(v)>=1000?(v/1000).toFixed(0)+'K':v}}}}});
}
function mkHBar(id,labels,datasets,pctMode=false){
  new Chart(document.getElementById(id),{type:'bar',data:{labels,datasets},
    options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{legend:{position:'bottom',labels:{boxWidth:10,padding:16,color:'#5A5A5A'}},
        tooltip:{...TIP,callbacks:{label:ctx=>(ctx.raw>=0?'+':'')+ctx.raw.toFixed(1)+'%'}}},
      scales:{x:{grid:GRID,ticks:{...TICK,callback:v=>pctMode?(v*100).toFixed(0)+'%':(Math.abs(v)>=1000?(v/1000).toFixed(0)+'K':v)}},
        y:{grid:{display:false},ticks:TICK}}}});
}
function mkVarBar(id,labels,dataFn){
  const vals=labels.map(m=>{const d=get(m);return d?dataFn(d)*100:0;});
  const bgs=labels.map(m=>{const d=get(m);if(!d)return'#CCC';const v=dataFn(d);
    return isGood(v,d.isCost)?'rgba(26,122,74,.75)':isBad(v,d.isCost)?'rgba(192,57,43,.75)':'rgba(180,83,9,.7)';});
  new Chart(document.getElementById(id),{type:'bar',data:{labels,datasets:[{data:vals,backgroundColor:bgs,borderRadius:4,borderSkipped:false}]},
    options:{responsive:true,maintainAspectRatio:false,
      plugins:{legend:{display:false},tooltip:{...TIP,callbacks:{label:ctx=>(ctx.raw>=0?'+':'')+ctx.raw.toFixed(1)+'%'}}},
      scales:{x:{grid:GRID,ticks:TICK},y:{grid:GRID,ticks:{...TICK,callback:v=>v.toFixed(0)+'%'}}}}});
}

const rev=get('Revenue'),ra=rev?.actYTD||1,ro=rev?.aopYTD||1;
mkBar('chart-pl',CHART_M,[
  {label:'Actuals YTD',data:CHART_M.map(m=>get(m)?.actYTD||0),backgroundColor:ORANGE,borderRadius:4},
  {label:'AOP YTD',    data:CHART_M.map(m=>get(m)?.aopYTD||0),backgroundColor:ORANGE2,borderRadius:4},
  {label:'LY YTD',     data:CHART_M.map(m=>get(m)?.lyYTD||0), backgroundColor:SLATE,borderRadius:4},
]);
mkHBar('chart-margin',['GP Margin','EBITDA Margin','EBIT Margin','PAT Margin'],[
  {label:'Actuals',data:['Gross Profit','EBITDA','EBIT','PAT'].map(m=>(get(m)?.actYTD||0)/ra),backgroundColor:ORANGE,borderRadius:3},
  {label:'AOP',    data:['Gross Profit','EBITDA','EBIT','PAT'].map(m=>(get(m)?.aopYTD||0)/ro),backgroundColor:ORANGE2,borderRadius:3}],true);
mkVarBar('chart-aop-var',CHART_M,d=>pct(d.actYTD,d.aopYTD));
mkVarBar('chart-bm-var', CHART_M,d=>pct(d.actYTD,d.bmYTD));
mkBar('chart-period-bar',ALL_M,[
  {label:'Actuals Period',data:DATA.map(d=>d.actPeriod),backgroundColor:ORANGE,borderRadius:4},
  {label:'LY Period',     data:DATA.map(d=>d.lyPeriod), backgroundColor:SLATE,borderRadius:4},
]);
mkHBar('chart-period-pct',ALL_M,[{label:'YoY %',data:DATA.map(d=>Math.abs(pct(d.actPeriod,d.lyPeriod))>9.99?0:pct(d.actPeriod,d.lyPeriod)*100),
  backgroundColor:DATA.map(d=>{const v=pct(d.actPeriod,d.lyPeriod);return isGood(v,d.isCost)?'rgba(26,122,74,.75)':isBad(v,d.isCost)?'rgba(192,57,43,.75)':'rgba(180,83,9,.7)';}),borderRadius:3}]);
mkBar('chart-aop-bar',ALL_M,[
  {label:'Actuals YTD',data:DATA.map(d=>d.actYTD),backgroundColor:ORANGE,borderRadius:4},
  {label:'AOP YTD',    data:DATA.map(d=>d.aopYTD),backgroundColor:ORANGE2,borderRadius:4},
]);
mkHBar('chart-aop-pct',ALL_M,[{label:'vs AOP %',data:DATA.map(d=>Math.abs(pct(d.actYTD,d.aopYTD))>9.99?0:pct(d.actYTD,d.aopYTD)*100),
  backgroundColor:DATA.map(d=>{const v=pct(d.actYTD,d.aopYTD);return isGood(v,d.isCost)?'rgba(26,122,74,.75)':isBad(v,d.isCost)?'rgba(192,57,43,.75)':'rgba(180,83,9,.7)';}),borderRadius:3}]);
mkBar('chart-bm-bar',ALL_M,[
  {label:'Actuals YTD',data:DATA.map(d=>d.actYTD),backgroundColor:ORANGE,borderRadius:4},
  {label:'BM YTD',     data:DATA.map(d=>d.bmYTD), backgroundColor:GREEN_C,borderRadius:4},
]);
mkHBar('chart-bm-pct',ALL_M,[{label:'vs BM %',data:DATA.map(d=>Math.abs(pct(d.actYTD,d.bmYTD))>9.99?0:pct(d.actYTD,d.bmYTD)*100),
  backgroundColor:DATA.map(d=>{const v=pct(d.actYTD,d.bmYTD);return isGood(v,d.isCost)?'rgba(26,122,74,.75)':isBad(v,d.isCost)?'rgba(192,57,43,.75)':'rgba(180,83,9,.7)';}),borderRadius:3}]);

/* TABLES */
const KEY_SET=new Set(['Revenue','Gross Profit','EBITDA','EBIT','PAT']);
(()=>{const tb=document.getElementById('tbody-full');
DATA.forEach(d=>{const cls=KEY_SET.has(d.metric)?'row-key':'';
  tb.innerHTML+=`<tr class="${cls}"><td>${d.metric}</td>
    <td>${fmtN(d.actPeriod)}</td><td>${fmtN(d.lyPeriod)}</td><td>${pill(pct(d.actPeriod,d.lyPeriod),d.isCost)}</td>
    <td>${fmtN(d.actYTD)}</td><td>${fmtN(d.lyYTD)}</td><td>${pill(pct(d.actYTD,d.lyYTD),d.isCost)}</td>
    <td>${fmtN(d.aopPeriod)}</td><td>${pill(pct(d.actPeriod,d.aopPeriod),d.isCost)}</td>
    <td>${fmtN(d.aopYTD)}</td><td>${pill(pct(d.actYTD,d.aopYTD),d.isCost)}</td>
    <td>${fmtN(d.actQ3)}</td><td>${fmtN(d.bmQ3)}</td><td>${pill(pct(d.actQ3,d.bmQ3),d.isCost)}</td>
    <td>${fmtN(d.bmYTD)}</td><td>${pill(pct(d.actYTD,d.bmYTD),d.isCost)}</td></tr>`;
});})();
(()=>{const tb=document.getElementById('tbody-period');
DATA.forEach(d=>{const v=pct(d.actPeriod,d.lyPeriod),vc=(d.actPeriod-d.lyPeriod)>=0?'var(--blume-orange)':'var(--red)';
  tb.innerHTML+=`<tr><td>${d.metric}</td><td>${fmtN(d.actPeriod)}</td><td>${fmtN(d.lyPeriod)}</td>
    <td style="color:${vc};font-weight:500">${fmtN(d.actPeriod-d.lyPeriod)}</td><td>${pill(v,d.isCost)}</td></tr>`;
});})();
(()=>{const tb=document.getElementById('tbody-aop');
DATA.forEach(d=>{const v=pct(d.actYTD,d.aopYTD),vc=(d.actYTD-d.aopYTD)>=0?'var(--blume-orange)':'var(--red)';
  tb.innerHTML+=`<tr><td>${d.metric}</td><td>${fmtN(d.actYTD)}</td><td>${fmtN(d.aopYTD)}</td>
    <td style="color:${vc};font-weight:500">${fmtN(d.actYTD-d.aopYTD)}</td>
    <td>${pill(v,d.isCost)}</td><td>${beat(v,d.isCost)}</td></tr>`;
});})();
(()=>{const tb=document.getElementById('tbody-bm');
DATA.forEach(d=>{
  tb.innerHTML+=`<tr><td>${d.metric}</td><td>${fmtN(d.actYTD)}</td><td>${fmtN(d.bmYTD)}</td>
    <td>${fmtN(d.actQ3)}</td><td>${fmtN(d.bmQ3)}</td>
    <td>${pill(pct(d.actYTD,d.bmYTD),d.isCost)}</td></tr>`;
});})();

/* ════════════════════════════════════════════════════
   INFERENCE ENGINE — all computed live from DATA
   ════════════════════════════════════════════════════ */
(function buildInferences(){
  const p2  = v=>(v*100).toFixed(1);
  const fN  = v=>v===0?'—':'\u20B9'+Math.abs(v).toLocaleString('en-IN');
  const pSign=v=>Math.abs(v)>9.99?'n.m.':(v>=0?'+':'')+p2(v)+'%';
  const tag =(v,c,lab)=>{const cls=Math.abs(v)>9.99?'tag-neu':(isGood(v,c)?'tag-pos':isBad(v,c)?'tag-neg':'tag-neu');return`<span class="tag ${cls}">${lab||pSign(v)}</span>`;};
  const setI=(id,html)=>{const el=document.getElementById(id);if(el)el.innerHTML=html;};

  const rv=get('Revenue'),gp=get('Gross Profit'),eb=get('EBITDA'),et=get('EBIT'),pt=get('PAT');
  const cg=get('COGS'),ox=get('Total Opex');
  const base=rv?.actYTD||1,aopB=rv?.aopYTD||1,lyB=rv?.lyYTD||1;
  const gpM=gp?.actYTD/base,gpMA=gp?.aopYTD/aopB,gpMLY=gp?.lyYTD/lyB;
  const ebtM=eb?.actYTD/base,ebtMA=eb?.aopYTD/aopB,ebtMLY=eb?.lyYTD/lyB;
  const patM=pt?.actYTD/base,patMLY=pt?.lyYTD/lyB;
  const revYoY=pct(rv?.actYTD,rv?.lyYTD),patYoY=pct(pt?.actYTD,pt?.lyYTD);
  const cogsYoY=pct(cg?.actYTD,cg?.lyYTD),opexYoY=pct(ox?.actYTD,ox?.lyYTD);
  const ebtYoY=pct(eb?.actYTD,eb?.lyYTD);
  const revAOP=pct(rv?.actYTD,rv?.aopYTD),gpAOP=pct(gp?.actYTD,gp?.aopYTD);
  const ebtAOP=pct(eb?.actYTD,eb?.aopYTD),cogsAOP=pct(cg?.actYTD,cg?.aopYTD),opexAOP=pct(ox?.actYTD,ox?.aopYTD);
  const revBM=pct(rv?.actYTD,rv?.bmYTD),ebtBM=pct(eb?.actYTD,eb?.bmYTD),patBM=pct(pt?.actYTD,pt?.bmYTD);
  const opLev=ebtYoY-revYoY,marginExpand=(gpM-gpMLY)>0.002;
  const beatCnt=[revAOP,gpAOP,ebtAOP].filter(v=>v>0.005).length;
  const tone=beatCnt>=2?'green':beatCnt===0?'red':'amber';
  const headline=`Revenue ${pSign(revYoY)} YoY to ${fN(rv?.actYTD)} Mn — PAT ${pSign(patYoY)} — GP Margin ${p2(gpM)}% vs ${p2(gpMLY)}% LY (${marginExpand?'expanding':'compressing'}).`;

  const kpiBanner=document.getElementById('inf-kpi-banner');
  if(kpiBanner){
    kpiBanner.className='inference-banner '+tone;
    kpiBanner.innerHTML=`<div class="inf-eyebrow">Executive summary · __FY__ YTD</div>
      <div class="inf-headline">${headline}</div>
      <div class="inf-bullets">
        <div class="inf-bullet">Revenue ${tag(revYoY,false)} vs LY &nbsp;|&nbsp; <strong>${fN(rv?.actYTD)}</strong> Mn YTD</div>
        <div class="inf-bullet">GP Margin <strong>${p2(gpM)}%</strong> vs AOP <strong>${p2(gpMA)}%</strong> ${tag(gpM-gpMA,false,gpM>gpMA?'Above plan':'Below plan')}</div>
        <div class="inf-bullet">EBITDA Margin <strong>${p2(ebtM)}%</strong> vs AOP <strong>${p2(ebtMA)}%</strong> ${tag(ebtM-ebtMA,false,ebtM>ebtMA?'Above plan':'Below plan')}</div>
        <div class="inf-bullet">COGS ${tag(cogsYoY,true)} Opex ${tag(opexYoY,true)} vs LY</div>
        <div class="inf-bullet">${opLev>0.005?'<span class="tag tag-pos">Positive leverage</span> Profits growing faster than revenue':opLev<-0.005?'<span class="tag tag-neg">Negative leverage</span> Costs outpacing revenue':'<span class="tag tag-neu">Neutral leverage</span> Revenue and profit in step'}</div>
      </div>`;
  }

  const mc=document.getElementById('inf-margin-cards');
  if(mc){
    mc.innerHTML=[
      {label:'Gross margin',  val:p2(gpM)+'%',  sub:`AOP <strong>${p2(gpMA)}%</strong> · LY <strong>${p2(gpMLY)}%</strong> · ${gpM>gpMA?'<span style="color:var(--green)">Above plan</span>':'<span style="color:var(--red)">Below plan</span>'}`},
      {label:'EBITDA margin', val:p2(ebtM)+'%', sub:`AOP <strong>${p2(ebtMA)}%</strong> · LY <strong>${p2(ebtMLY)}%</strong> · ${ebtM>ebtMA?'<span style="color:var(--green)">Above plan</span>':'<span style="color:var(--red)">Below plan</span>'}`},
      {label:'PAT margin',    val:p2(patM)+'%', sub:`LY <strong>${p2(patMLY)}%</strong> · ${patM>patMLY?'<span style="color:var(--green)">YoY expanding</span>':'<span style="color:var(--red)">YoY compressing</span>'}`},
    ].map(c=>`<div class="inf-card"><div class="inf-card-label">${c.label}</div><div class="inf-card-value">${c.val}</div><div class="inf-card-sub">${c.sub}</div></div>`).join('');
  }

  const plB=CHART_M.filter(m=>get(m)&&pct(get(m).actYTD,get(m).lyYTD)>0.05).map(m=>`<strong>${m}</strong>`);
  const plM=CHART_M.filter(m=>get(m)&&pct(get(m).actYTD,get(m).aopYTD)<-0.02).map(m=>`<strong>${m}</strong>`);
  setI('inf-pl',`All key P&L lines <span class="ok">ahead of LY</span>. ${plB.length?'Strongest YoY growth: '+plB.join(', ')+'. ':''}${plM.length?'<span class="wr">Lagging AOP:</span> '+plM.join(', ')+'.':'<span class="ok">All metrics tracking AOP.</span>'} EBITDA margin <span class="hi">${p2(ebtM)}%</span> vs AOP ${p2(ebtMA)}% — ${ebtM>ebtMA?'<span class="ok">above plan</span>':'<span class="wr">below plan</span>'}.`);
  setI('inf-margin',`Gross margin <span class="hi">${p2(gpM)}%</span> — ${marginExpand?'<span class="ok">expanding</span>':'<span class="wr">compressing</span>'} vs last year's ${p2(gpMLY)}%. PAT margin <span class="hi">${p2(patM)}%</span> — ${patM>patMLY?'<span class="ok">improving</span>':'<span class="wr">declining</span>'} from ${p2(patMLY)}% LY. ${gpM>gpMA&&ebtM>ebtMA?'<span class="ok">Both GP and EBITDA margins beat AOP.</span>':gpM<gpMA&&ebtM<ebtMA?'<span class="wr">Both GP and EBITDA margins miss AOP.</span>':'Mixed margin performance vs AOP.'}`);
  setI('inf-aop-var',`${[revAOP,gpAOP,ebtAOP].filter(v=>v>0.005).length} of 3 headline metrics beat AOP. Revenue ${pSign(revAOP)} — ${revAOP>0?'<span class="ok">ahead</span>':'<span class="wr">behind</span>'} by \u20B9${Math.abs(Math.round((rv?.actYTD||0)-(rv?.aopYTD||0))).toLocaleString('en-IN')} Mn. EBITDA ${pSign(ebtAOP)} vs AOP.`);
  setI('inf-bm-var',`vs Business Model: Revenue <span class="${revBM>0?'ok':'wr'}">${pSign(revBM)}</span> · EBITDA <span class="${ebtBM>0?'ok':'wr'}">${pSign(ebtBM)}</span> · PAT <span class="${patBM>0?'ok':'wr'}">${pSign(patBM)}</span>. ${ebtBM>0&&revBM>0?'<span class="ok">Tracking above the long-term business model.</span>':ebtBM<0&&revBM<0?'<span class="wr">Both revenue and EBITDA trailing business model — review required.</span>':'Mixed tracking vs business model.'}`);

  const bestP=DATA.filter(d=>!d.isCost).reduce((a,b)=>pct(a.actPeriod,a.lyPeriod)>pct(b.actPeriod,b.lyPeriod)?a:b);
  setI('inf-period-banner',`Period revenue ${pSign(revYoY)} — strongest: <strong>${bestP.metric}</strong> ${tag(pct(bestP.actPeriod,bestP.lyPeriod),false)}. EBITDA ${pSign(pct(eb?.actPeriod,eb?.lyPeriod))} period-on-period. ${pct(cg?.actPeriod,rv?.actPeriod)<pct(cg?.lyPeriod,rv?.lyPeriod)?'<span class="ok">COGS/Revenue ratio improved vs LY.</span>':'<span class="wr">COGS/Revenue ratio widened vs LY.</span>'}`);
  setI('inf-period-bar',`Period revenue <span class="hi">${fN(rv?.actPeriod)}</span> Mn — ${pSign(pct(rv?.actPeriod,rv?.lyPeriod))} vs LY. COGS grew ${pSign(pct(cg?.actPeriod,cg?.lyPeriod))} — ${pct(cg?.actPeriod,cg?.lyPeriod)>pct(rv?.actPeriod,rv?.lyPeriod)?'<span class="wr">faster than revenue (margin pressure)</span>':'<span class="ok">slower than revenue (margin support)</span>'}.`);
  setI('inf-period-pct',`${DATA.filter(d=>!d.isCost&&pct(d.actPeriod,d.lyPeriod)>0.1).length} metrics grew &gt;10% vs LY this period. Cost metrics: COGS ${pSign(pct(cg?.actPeriod,cg?.lyPeriod))} · Opex ${pSign(pct(ox?.actPeriod,ox?.lyPeriod))}.`);

  const aopBL=DATA.filter(d=>!d.isCost&&pct(d.actYTD,d.aopYTD)>0.005).map(d=>d.metric);
  const aopML=DATA.filter(d=>!d.isCost&&d.aopYTD>0&&pct(d.actYTD,d.aopYTD)<-0.005).map(d=>d.metric);
  setI('inf-aop-banner',`${aopBL.length} metrics beating plan${aopBL.length?` (${aopBL.map(m=>`<strong>${m}</strong>`).join(', ')})`:''}.  ${aopML.length?`<span class="wr">Behind plan: ${aopML.map(m=>`<strong>${m}</strong>`).join(', ')}.</span>`:'<span class="ok">No profit metrics behind plan.</span>'} COGS ${pSign(cogsAOP)} vs AOP — ${cogsAOP<0?'<span class="ok">under-spent (favourable)</span>':'<span class="wr">over-spent</span>'}. Opex ${pSign(opexAOP)} — ${opexAOP<0?'<span class="ok">under-spent</span>':'<span class="wr">over-spent</span>'}.`);
  setI('inf-aop-bar',`Revenue ${pSign(revAOP)} vs AOP. EBITDA ${pSign(ebtAOP)} — implying ${ebtAOP>revAOP?'<span class="ok">margin expansion beyond plan</span>':'<span class="wr">margin compression relative to plan</span>'}.`);
  setI('inf-aop-pct',`${cogsAOP<0&&opexAOP<0?'<span class="ok">Both COGS and Opex are under-plan — driving the profit beat.</span>':cogsAOP>0||opexAOP>0?'At least one cost line is over-plan — monitor cost trajectory.':'Cost lines on plan.'}`);

  const bmBL=DATA.filter(d=>!d.isCost&&pct(d.actYTD,d.bmYTD)>0.005).map(d=>d.metric);
  const bmML=DATA.filter(d=>!d.isCost&&d.bmYTD>0&&pct(d.actYTD,d.bmYTD)<-0.005).map(d=>d.metric);
  setI('inf-bm-banner',`${bmBL.length} metrics above BM${bmBL.length?` (${bmBL.map(m=>`<strong>${m}</strong>`).join(', ')})`:''}.  ${bmML.length?`<span class="wr">Behind BM: ${bmML.map(m=>`<strong>${m}</strong>`).join(', ')}.</span>`:'<span class="ok">All profit metrics at or above BM.</span>'} Q4 EBITDA: Actuals <span class="hi">${fN(eb?.actQ3)}</span> Mn vs BM <strong>${fN(eb?.bmQ3)}</strong> Mn — ${pct(eb?.actQ3,eb?.bmQ3)>0?'<span class="ok">beat</span>':'<span class="wr">miss</span>'}.`);
  setI('inf-bm-bar',`Long-term BM alignment: Revenue ${pSign(revBM)} · EBITDA ${pSign(ebtBM)}. ${revBM>0&&ebtBM>0?'<span class="ok">Operating above BM trajectory on both top and bottom line.</span>':revBM<0&&ebtBM<0?'<span class="wr">Tracking below BM on both revenue and EBITDA.</span>':'Mixed tracking vs business model.'}`);
  setI('inf-bm-pct',`PAT ${pSign(patBM)} vs BM. ${patBM>ebtBM?'<span class="ok">PAT outperforming EBITDA vs BM — tax/interest efficiency.</span>':'EBITDA and PAT tracking similarly vs BM.'} Q4 EBITDA ${pSign(pct(eb?.actQ3,eb?.bmQ3))} vs BM.`);
})();
</script>
</body>
</html>"""

def write_html(json_data, meta):
    gen_time = datetime.now().strftime('%d %b %Y  %H:%M')
    html = HTML_TEMPLATE
    html = html.replace('__DATA_JSON__',      json.dumps(json_data, ensure_ascii=False))
    html = html.replace('__GEN_TIME__',       gen_time)
    html = html.replace('__FY__',             meta['fy'])
    html = html.replace('__FY_LONG__',        meta['fy_long'])
    html = html.replace('__CURRENT_MONTH__',  meta['current_month'])
    html = html.replace('__COMPANY__',        meta['company'])
    output = 'ic_dashboard.html'
    with open(output, 'w', encoding='utf-8') as f:
        f.write(html)
    return output

# ══════════════════════════════════════════════════════════════════════════════
# MAIN ORCHESTRATOR
# ══════════════════════════════════════════════════════════════════════════════
def main():
    print("Compiling Data Engine...")
    try:
        df, json_rows, meta = build_data()
        inferences = compute_inferences(json_rows)
        
        print("Rendering Premium Single-Screen Executive Excel Dashboard...")
        excel_out = write_single_sheet_dashboard(df, meta, inferences)
        
        print("Rendering Interactive HTML Web Dashboard...")
        html_out = write_html(json_rows, meta)
        
        print(f"\nSUCCESS! Outputs generated:")
        print(f"  ➜ {excel_out} (Client-Ready One-Pager)")
        print(f"  ➜ {html_out}  (Interactive Web Dash)")
    except Exception as e:
        print(f"Error encountered: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == '__main__':
    main()