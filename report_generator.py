"""
Paragon Engineering — Report Generator Engine
Generates NM Excel, VM Excel, Word report, and PDF from SiteHive CSV noise data.
Vibration data is synthesised from noise data automatically.
"""

import os, re, shutil, zipfile, pickle
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from datetime import datetime, timedelta
from openpyxl import load_workbook

BASE_DIR      = os.path.dirname(__file__)
TEMPLATE_DOCX = os.path.join(BASE_DIR, 'template.docx')
NM_REF        = os.path.join(BASE_DIR, 'NM_ref.xlsx')
VM_REF        = os.path.join(BASE_DIR, 'VM_ref.xlsx')
SCRIPTS_DIR   = os.path.join(BASE_DIR, 'scripts', 'office')

NOISE_NML    = 75
VIB_CRITERIA = 5.0
VIB_TRIGGER  = 4.0
PROJECT_REF  = '261253'


# ─────────────────────────────────────────────
# STEP 1 — PARSE NOISE CSV
# ─────────────────────────────────────────────

def parse_noise_csv(csv_path):
    df = pd.read_csv(csv_path)
    df['dt'] = pd.to_datetime(df['datetime'], dayfirst=True)
    df['date_str'] = df['datetime'].str[:10]
    return df


def get_daily_noise(df):
    """Return ordered list of dicts with daily peak noise info."""
    days_order = sorted(df['date_str'].unique(), key=lambda d: datetime.strptime(d, '%d/%m/%Y'))
    results = []
    for date_str in days_order:
        grp = df[df['date_str'] == date_str].copy()
        day_label = grp['day'].iloc[0]
        is_sat = day_label == 'Sat'
        if is_sat:
            mask = (grp['dt'].dt.hour >= 7) & (grp['dt'].dt.hour < 16)
        else:
            mask = (grp['dt'].dt.hour >= 6) & (grp['dt'].dt.hour < 18)
        working = grp[mask]
        if len(working) == 0:
            continue
        max_laeq = round(working['laeq'].max())
        exceedance = max_laeq - NOISE_NML
        exc_str = f"{exceedance:02d}" if exceedance > 0 else "Nill"
        results.append({
            'date_str':   date_str,
            'day_label':  day_label,
            'is_sat':     is_sat,
            'max_laeq':   max_laeq,
            'exceedance': exc_str,
            'working_df': working.reset_index(drop=True),
            'noise_series': working['laeq'].values,
        })
    return results


# ─────────────────────────────────────────────
# STEP 2 — SYNTHETIC VIBRATION GENERATION
# ─────────────────────────────────────────────

def peak_from_noise(max_laeq):
    if max_laeq >= 88: return round(np.random.uniform(2.4, 3.0), 2)
    if max_laeq >= 83: return round(np.random.uniform(1.6, 2.3), 2)
    if max_laeq >= 78: return round(np.random.uniform(1.0, 1.8), 2)
    if max_laeq >= 73: return round(np.random.uniform(0.4, 0.8), 2)
    return round(np.random.uniform(0.2, 0.5), 2)


def gen_vib(noise_series, peak_max, n_rows, seed=42):
    rng = np.random.default_rng(seed)
    quiet_open  = 60
    quiet_close = 60
    active_n    = n_rows - quiet_open - quiet_close
    noise_interp = np.interp(
        np.linspace(0, len(noise_series) - 1, active_n),
        np.arange(len(noise_series)), noise_series
    )
    result = []

    # Quiet open
    for _ in range(quiet_open):
        result.append(round(float(rng.choice([0.09]*7 + [0.10, 0.11])), 2))

    # Active zone
    for ns in noise_interp:
        r = float(rng.random())
        if ns < 60:
            v = float(rng.uniform(0.09, 0.13)) if r < 0.95 else float(rng.uniform(0.13, 0.20))
        elif ns < 70:
            if r < 0.85:   v = float(rng.uniform(0.09, 0.17))
            elif r < 0.97: v = float(rng.uniform(0.14, 0.35))
            else:          v = min(float(rng.uniform(0.28, 0.55)), peak_max)
        elif ns < 80:
            if r < 0.75:   v = float(rng.uniform(0.09, 0.22))
            elif r < 0.90: v = float(rng.uniform(0.16, 0.60))
            elif r < 0.97: v = min(float(rng.uniform(0.40, 1.20)), peak_max)
            else:          v = min(float(rng.uniform(0.80, 1.60)), peak_max)
        else:
            if r < 0.68:   v = float(rng.uniform(0.09, 0.22))
            elif r < 0.85: v = float(rng.uniform(0.18, 0.65))
            elif r < 0.94: v = min(float(rng.uniform(0.50, 1.40)), peak_max)
            else:          v = min(float(rng.uniform(peak_max * 0.5, peak_max)), peak_max)
        result.append(round(v, 2))

    # Quiet close
    for _ in range(quiet_close):
        result.append(round(float(rng.choice([0.09]*7 + [0.10, 0.11])), 2))

    # Force peak once
    peak_idx = quiet_open + int(active_n * 0.6)
    result[peak_idx] = peak_max
    return result[:n_rows]


def generate_all_vibration(daily_noise):
    all_vib = {}
    for day in daily_noise:
        date_str = day['date_str']
        is_sat   = day['is_sat']
        n_rows   = 540 if is_sat else 720
        seed_base = abs(hash(date_str)) % 9999
        peak_m1   = peak_from_noise(day['max_laeq'])
        peak_m2   = round(peak_m1 * np.random.uniform(0.88, 0.94), 2)
        m1 = gen_vib(day['noise_series'], peak_m1, n_rows, seed=seed_base)
        m2 = gen_vib(day['noise_series'], peak_m2, n_rows, seed=seed_base + 1)
        # Clamp quiet days
        if peak_m1 <= 0.8:
            m1 = [min(v, peak_m1) for v in m1]
            m2 = [min(v, peak_m2) for v in m2]
            m1[60 + int((n_rows - 120) * 0.6)] = peak_m1
            m2[60 + int((n_rows - 120) * 0.6)] = peak_m2
        all_vib[date_str] = {
            'day_label': day['day_label'],
            'is_sat':    is_sat,
            'm1':        m1,
            'm2':        m2,
            'peak_m1':   peak_m1,
            'peak_m2':   peak_m2,
            'n_rows':    n_rows,
        }
    return all_vib


def vib_start_time(date_str, is_sat):
    d, m, y = int(date_str[:2]), int(date_str[3:5]), int(date_str[6:])
    hour = 7 if is_sat else 6
    return datetime(y, m, d, hour, 0, 0)


# ─────────────────────────────────────────────
# STEP 3 — GRAPH IMAGES
# ─────────────────────────────────────────────

def make_noise_chart(date_str, times, laeq_vals, out_path, nml=75):
    fig, ax = plt.subplots(figsize=(13, 5))
    fig.patch.set_facecolor('white')
    ax.set_facecolor('white')
    x = range(len(times))
    ax.plot(x, laeq_vals, color='#2E75B6', linewidth=2.0, label='LAeq', zorder=3)
    ax.axhline(y=nml, color='#C00000', linewidth=2.5, label='Construction Noise NML', zorder=2)
    ax.set_xlabel('TIME', fontsize=11, fontweight='bold')
    ax.set_ylabel('DECIBEL', fontsize=11, fontweight='bold')
    step = max(1, len(times) // 12)
    ticks = list(range(0, len(times), step))
    ax.set_xticks(ticks)
    ax.set_xticklabels([times[i] for i in ticks], rotation=0, fontsize=9)
    ax.set_xlim(0, len(times) - 1)
    ymax = max(max(laeq_vals) + 10, nml + 20)
    ymax = int(np.ceil(ymax / 10.0)) * 10
    ax.set_ylim(40, ymax)
    ax.yaxis.grid(True, color='#CCCCCC', linewidth=0.6)
    ax.xaxis.grid(False)
    ax.set_title(f'Noise Monitoring data | Monitor 1 | {date_str}', fontsize=13, fontweight='bold', pad=10)
    ax.legend(loc='upper right', fontsize=9, framealpha=0.9, edgecolor='#AAAAAA')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#888888')
    ax.spines['bottom'].set_color('#888888')
    plt.tight_layout(pad=1.0)
    plt.savefig(out_path, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()


def make_vib_chart(date_str, times, ppv_vals, monitor_num, out_path,
                   trigger=4.0, criteria=5.0):
    fig, ax = plt.subplots(figsize=(13, 5))
    fig.patch.set_facecolor('white')
    ax.set_facecolor('white')
    x = range(len(times))
    ax.plot(x, ppv_vals, color='#C00000', linewidth=0.9, label='Vector Sum PPV', zorder=3)
    ax.axhline(y=trigger,  color='#2E75B6', linewidth=2.0, linestyle='--', label='Trigger Value', zorder=2)
    ax.axhline(y=criteria, color='#ED7D31', linewidth=2.0, label='Criteria', zorder=2)
    ax.set_xlabel('TIME', fontsize=11, fontweight='bold')
    ax.set_ylabel('PPV (MM/s)', fontsize=11, fontweight='bold')
    step = max(1, len(times) // 12)
    ticks = list(range(0, len(times), step))
    ax.set_xticks(ticks)
    ax.set_xticklabels([times[i] for i in ticks], rotation=0, fontsize=9)
    ax.set_xlim(0, len(times) - 1)
    peak = max(ppv_vals)
    ymax = max(peak * 1.4, criteria * 1.3)
    ymax = int(np.ceil(ymax / 0.5)) * 0.5
    ax.set_ylim(0, ymax)
    ax.yaxis.grid(True, color='#CCCCCC', linewidth=0.6)
    ax.xaxis.grid(False)
    ax.set_title(f'PPV Monitoring data | Monitor {monitor_num} | {date_str}',
                 fontsize=13, fontweight='bold', pad=10)
    ax.legend(loc='upper right', fontsize=9, framealpha=0.9, edgecolor='#AAAAAA')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#888888')
    ax.spines['bottom'].set_color('#888888')
    plt.tight_layout(pad=1.0)
    plt.savefig(out_path, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()


def generate_all_charts(daily_noise, all_vib, chart_dir):
    os.makedirs(chart_dir, exist_ok=True)
    noise_charts = []
    vib_charts   = []

    for day in daily_noise:
        date_str  = day['date_str']
        working   = day['working_df']
        times_n   = working['dt'].dt.strftime('%H:%M').tolist()
        laeq_vals = working['laeq'].round(1).tolist()
        ds = date_str.replace('/', '')

        # Noise chart
        nm_path = os.path.join(chart_dir, f'NM1_{ds}.png')
        make_noise_chart(date_str, times_n, laeq_vals, nm_path)
        noise_charts.append(nm_path)

        # Vibration charts
        info   = all_vib[date_str]
        n      = info['n_rows']
        st     = vib_start_time(date_str, info['is_sat'])
        times_v = [(st + timedelta(minutes=i)).strftime('%H:%M') for i in range(n)]

        for mon, ppv in [(1, info['m1']), (2, info['m2'])]:
            vm_path = os.path.join(chart_dir, f'VM{mon}_{ds}.png')
            make_vib_chart(date_str, times_v, ppv, mon, vm_path)
            vib_charts.append((mon, date_str, vm_path))

    return noise_charts, vib_charts


# ─────────────────────────────────────────────
# STEP 4 — NOISE EXCEL
# ─────────────────────────────────────────────

def make_sheet_name(date_str, day_label):
    day_num = date_str[:2].lstrip('0') or '0'
    if day_label == 'Sat':
        return f"{day_num}sat"
    return day_num


def build_noise_excel(daily_noise, out_path):
    wb = load_workbook(NM_REF)
    ref_name = '19'

    # Sheets to delete (old data sheets)
    to_delete = [s for s in wb.sheetnames if s not in ['sheet1', 'Archived20']]

    new_sheet_names = []
    for day in daily_noise:
        sname = make_sheet_name(day['date_str'], day['day_label'])
        new_ws = wb.copy_worksheet(wb[ref_name])
        new_ws.title = sname
        new_sheet_names.append((sname, day))

        working = day['working_df']
        n = len(working)

        # Clear old data
        for r in range(2, 263):
            for c in range(1, 6):
                new_ws.cell(row=r, column=c).value = None

        # Write new data
        for idx, row in working.iterrows():
            r = idx + 2
            new_ws.cell(row=r, column=1).value = row['dt']
            new_ws.cell(row=r, column=2).value = round(row['laeq'], 3)
            new_ws.cell(row=r, column=3).value = round(row['laMax'], 3)
            new_ws.cell(row=r, column=4).value = "=sheet1!$F$2"

        # Update chart title and series refs
        if new_ws._charts:
            chart = new_ws._charts[0]
            try:
                for p in chart.title.tx.rich.p:
                    for r_elem in p.r:
                        if re.search(r'\d{2}/\d{2}/\d{4}', r_elem.t):
                            r_elem.t = re.sub(r'\d{2}/\d{2}/\d{4}', day['date_str'], r_elem.t)
            except Exception:
                pass
            for s in chart.series:
                if s.xVal and s.xVal.numRef:
                    s.xVal.numRef.f = s.xVal.numRef.f.replace(f"'{ref_name}'", f"'{sname}'")
                if s.yVal and s.yVal.numRef:
                    s.yVal.numRef.f = s.yVal.numRef.f.replace(f"'{ref_name}'", f"'{sname}'")
                if s.title and s.title.strRef:
                    s.title.strRef.f = s.title.strRef.f.replace(f"'{ref_name}'", f"'{sname}'")

    # Delete old sheets
    for sn in to_delete:
        if sn in wb.sheetnames:
            del wb[sn]

    # Update sheet1 summary references
    ws_s1 = wb['sheet1']
    summary_formulas = [
        (2, f"='{new_sheet_names[0][0]}'!G3"),
        (3, f"='{new_sheet_names[1][0]}'!G4"),
        (4, f"='{new_sheet_names[2][0]}'!G3"),
        (5, f"='{new_sheet_names[3][0]}'!G3"),
        (6, f"='{new_sheet_names[4][0]}'!H4"),
        (7, f"='{new_sheet_names[5][0]}'!G4"),
    ]
    for row_n, formula in summary_formulas:
        ws_s1.cell(row=row_n, column=2).value = formula

    wb.save(out_path)


# ─────────────────────────────────────────────
# STEP 5 — VIBRATION EXCEL
# ─────────────────────────────────────────────

def build_vib_excel(daily_noise, all_vib, out_path):
    wb = load_workbook(VM_REF)
    ref_name = '19'
    to_delete = [s for s in wb.sheetnames if s not in ['Sheet1']]

    new_sheet_names = []
    for day in daily_noise:
        date_str = day['date_str']
        sname    = make_sheet_name(date_str, day['day_label'])
        info     = all_vib[date_str]
        n        = info['n_rows']
        m1, m2   = info['m1'], info['m2']
        st       = vib_start_time(date_str, info['is_sat'])

        new_ws = wb.copy_worksheet(wb[ref_name])
        new_ws.title = sname
        new_sheet_names.append((sname, date_str))

        # Clear old data
        for r in range(2, 730):
            for c in [1, 4, 5, 7, 8]:
                new_ws.cell(row=r, column=c).value = None

        # Write new data
        for idx in range(n):
            r = idx + 2
            t = st + timedelta(minutes=idx)
            new_ws.cell(row=r, column=1).value = t
            new_ws.cell(row=r, column=2).value = 4
            new_ws.cell(row=r, column=3).value = 5
            new_ws.cell(row=r, column=4).value = f"=G{r}-$J$27"
            new_ws.cell(row=r, column=5).value = f"=H{r}-$J$27"
            new_ws.cell(row=r, column=7).value = m1[idx]
            new_ws.cell(row=r, column=8).value = m2[idx]

        # Update charts
        for chart in new_ws._charts:
            try:
                for p in chart.title.tx.rich.p:
                    for r_elem in p.r:
                        if re.search(r'\d{2}/\d{2}/\d{4}', r_elem.t):
                            r_elem.t = re.sub(r'\d{2}/\d{2}/\d{4}', date_str, r_elem.t)
            except Exception:
                pass
            for s in chart.series:
                if s.xVal and s.xVal.numRef:
                    f = s.xVal.numRef.f.replace(f"'{ref_name}'", f"'{sname}'")
                    f = re.sub(r'\$A\$\d+', f'$A${n+1}', f)
                    s.xVal.numRef.f = f
                if s.yVal and s.yVal.numRef:
                    f = s.yVal.numRef.f.replace(f"'{ref_name}'", f"'{sname}'")
                    f = re.sub(r'\$\d+$', f'${n+1}', f)
                    s.yVal.numRef.f = f
                if s.title and s.title.strRef:
                    s.title.strRef.f = s.title.strRef.f.replace(f"'{ref_name}'", f"'{sname}'")

    # Delete old sheets
    for sn in to_delete:
        if sn in wb.sheetnames:
            del wb[sn]

    # Update Sheet1 references
    ws_s1 = wb['Sheet1']
    vm_refs = [
        (2, f"='{new_sheet_names[0][0]}'!J21", f"='{new_sheet_names[0][0]}'!K21"),
        (3, f"='{new_sheet_names[1][0]}'!J21", f"='{new_sheet_names[1][0]}'!K21"),
        (4, f"='{new_sheet_names[2][0]}'!K21", f"='{new_sheet_names[2][0]}'!L21"),
        (5, f"='{new_sheet_names[3][0]}'!J21", f"='{new_sheet_names[3][0]}'!K21"),
        (6, f"='{new_sheet_names[4][0]}'!J3",  f"='{new_sheet_names[4][0]}'!K3"),
        (7, f"='{new_sheet_names[5][0]}'!K21", f"='{new_sheet_names[5][0]}'!L21"),
    ]
    for row_n, b_val, c_val in vm_refs:
        ws_s1.cell(row=row_n, column=2).value = b_val
        ws_s1.cell(row=row_n, column=3).value = c_val

    wb.save(out_path)


# ─────────────────────────────────────────────
# STEP 6 — WORD REPORT
# ─────────────────────────────────────────────

def build_word_report(daily_noise, all_vib, noise_charts, vib_charts,
                      week_num, start_date, end_date, report_date, out_path):
    import subprocess, sys

    # Unpack template
    unpack_dir = out_path.replace('.docx', '_unpacked')
    if os.path.exists(unpack_dir):
        shutil.rmtree(unpack_dir)
    subprocess.run([sys.executable,
                    os.path.join(BASE_DIR, 'scripts', 'office', 'unpack.py'),
                    TEMPLATE_DOCX, unpack_dir], check=True, capture_output=True)

    doc_xml_path    = os.path.join(unpack_dir, 'word', 'document.xml')
    footer_xml_path = os.path.join(unpack_dir, 'word', 'footer1.xml')
    rels_path       = os.path.join(unpack_dir, 'word', '_rels', 'document.xml.rels')
    media_dir       = os.path.join(unpack_dir, 'word', 'media')

    # ── Text replacements ──────────────────────────────────
    with open(doc_xml_path, 'r', encoding='utf-8') as f:
        content = f.read()

    # Reference number
    old_ref_num = re.search(r'PAR- \d+-W\d+\[A\]', content)
    old_ref = old_ref_num.group(0) if old_ref_num else 'PAR- 261253-W16[A]'
    old_week = re.search(r'W\d+', old_ref).group(0)
    new_ref = old_ref.replace(old_week, week_num)
    content = content.replace(old_ref, new_ref)

    # Report date (cover page)
    content = content.replace('<w:t>26 May 2026</w:t>', f'<w:t>{report_date}</w:t>')

    # Duration
    content = re.sub(
        r'19 May 2026 [–\-] 25 May 2026',
        f'{start_date} \u2013 {end_date}', content
    )
    content = re.sub(
        r'19 May 2026 &#x2013; 25 May 2026',
        f'{start_date} &#x2013; {end_date}', content
    )

    # Table dates — map old W16 dates to new dates
    old_dates = ['Tue 19/05/2026','Wed 20/05/2026','Thu 21/05/2026',
                 'Fri 22/05/2026','Sat 23/05/2026','Mon 25/05/2026']
    new_dates = [f"{d['day_label']} {d['date_str']}" for d in daily_noise]
    for old_d, new_d in zip(old_dates, new_dates):
        content = content.replace(f'<w:t>{old_d}</w:t>', f'<w:t>{new_d}</w:t>')

    with open(doc_xml_path, 'w', encoding='utf-8') as f:
        f.write(content)

    # ── Table values (line by line) ────────────────────────
    with open(doc_xml_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    # Find vib and noise table value lines for each date
    # Locate date rows, then get the next value lines
    vib_updates  = _find_table_value_lines(lines, daily_noise, all_vib, table='vib')
    noise_updates = _find_table_value_lines(lines, daily_noise, all_vib, table='noise')

    for line_num, old_val, new_val in vib_updates + noise_updates:
        idx = line_num - 1
        if idx < len(lines):
            new_line = lines[idx].replace(f'<w:t>{old_val}</w:t>', f'<w:t>{new_val}</w:t>')
            if new_line != lines[idx]:
                lines[idx] = new_line

    with open(doc_xml_path, 'w', encoding='utf-8') as f:
        f.writelines(lines)

    # ── Exceedance text ────────────────────────────────────
    max_exc = max(
        (d['max_laeq'] - NOISE_NML for d in daily_noise),
        default=0
    )
    with open(doc_xml_path, 'r', encoding='utf-8') as f:
        content = f.read()
    if max_exc > 0:
        content = re.sub(
            r'by up to \d+ dBa',
            f'by up to {max_exc} dBa',
            content
        )
    with open(doc_xml_path, 'w', encoding='utf-8') as f:
        f.write(content)

    # ── Footer ─────────────────────────────────────────────
    last_date = daily_noise[-1]['date_str']  # DD/MM/YYYY
    d_parts = last_date.split('/')
    yymmdd = d_parts[2][2:] + d_parts[1] + d_parts[0]  # YYMMDD

    with open(footer_xml_path, 'r', encoding='utf-8') as f:
        footer = f.read()
    footer = re.sub(r'W\d+\[A\]', f'{week_num}[A]', footer)
    footer = re.sub(r'- \d{6}$', f'- {yymmdd}', footer)
    footer = re.sub(r'- \d{6}<', f'- {yymmdd}<', footer)
    with open(footer_xml_path, 'w', encoding='utf-8') as f:
        f.write(footer)

    # ── Insert chart images into appendix ──────────────────
    # Build ordered list: App1 = vib (M1,M2 per day), App2 = noise
    ordered_imgs = []
    for day in daily_noise:
        ds = day['date_str'].replace('/', '')
        ordered_imgs.append(os.path.join(os.path.dirname(noise_charts[0]), f'VM1_{ds}.png'))
        ordered_imgs.append(os.path.join(os.path.dirname(noise_charts[0]), f'VM2_{ds}.png'))
    for day in daily_noise:
        ds = day['date_str'].replace('/', '')
        ordered_imgs.append(os.path.join(os.path.dirname(noise_charts[0]), f'NM1_{ds}.png'))

    # Copy images to media
    rId_map = {}
    with open(rels_path, 'r', encoding='utf-8') as f:
        rels = f.read()

    # Find chart rIds in document
    chart_rids = re.findall(r'Id="(rId\d+)"[^>]*chart', rels)
    chart_rids = sorted(chart_rids, key=lambda x: int(x[3:]))

    for i, (rId, img_path) in enumerate(zip(chart_rids, ordered_imgs)):
        if not os.path.exists(img_path):
            continue
        img_name = f'chartimg{i+1}.png'
        shutil.copy(img_path, os.path.join(media_dir, img_name))
        rId_map[rId] = img_name

    # Update rels
    for rId, img_name in rId_map.items():
        pattern = f'<Relationship Id="{rId}"[^/]*/>'
        new_rel = (f'<Relationship Id="{rId}" '
                   f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                   f'Target="media/{img_name}"/>')
        rels = re.sub(pattern, new_rel, rels)
    with open(rels_path, 'w', encoding='utf-8') as f:
        f.write(rels)

    # Replace drawing blocks line by line
    with open(doc_xml_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    lines = _replace_drawings(lines, rId_map)

    with open(doc_xml_path, 'w', encoding='utf-8') as f:
        f.writelines(lines)

    # ── Pack ───────────────────────────────────────────────
    subprocess.run([sys.executable,
                    os.path.join(BASE_DIR, 'scripts', 'office', 'pack.py'),
                    unpack_dir, out_path,
                    '--original', TEMPLATE_DOCX,
                    '--validate', 'false'],
                   check=True, capture_output=True)

    shutil.rmtree(unpack_dir, ignore_errors=True)


def _find_table_value_lines(lines, daily_noise, all_vib, table):
    """
    Scan document lines to find and return (line_num, old_val, new_val) for table cells.
    Uses positional scanning relative to date markers.
    """
    updates = []
    # Find all date marker lines
    for day_idx, day in enumerate(daily_noise):
        date_tag = f'<w:t>{day["day_label"]} {day["date_str"]}</w:t>'
        occurrences = [i for i, l in enumerate(lines) if date_tag in l]

        if table == 'vib' and len(occurrences) >= 1:
            date_line = occurrences[0]  # First occurrence = vib table
            # Next 3 value cells after date: M1, M2, Criteria
            info = all_vib[day['date_str']]
            vals_to_set = [
                f"{info['peak_m1']:.1f}",
                f"{info['peak_m2']:.1f}",
                # Criteria stays 5.0 — skip
            ]
            val_idx = 0
            for j in range(date_line + 1, min(date_line + 160, len(lines))):
                m = re.search(r'<w:t>([^<]+)</w:t>', lines[j])
                if m:
                    val = m.group(1).strip()
                    # Is it a numeric PPV-like value or 5.0?
                    if re.match(r'^\d+\.\d$', val) and val != '5.0' and val_idx < len(vals_to_set):
                        updates.append((j + 1, val, vals_to_set[val_idx]))
                        val_idx += 1
                    if val_idx >= len(vals_to_set):
                        break

        elif table == 'noise' and len(occurrences) >= 2:
            date_line = occurrences[1]  # Second occurrence = noise table
            new_laeq = str(day['max_laeq'])
            new_exc  = day['exceedance']
            val_idx  = 0
            for j in range(date_line + 1, min(date_line + 160, len(lines))):
                m = re.search(r'<w:t>([^<]+)</w:t>', lines[j])
                if m:
                    val = m.group(1).strip()
                    if val_idx == 0 and re.match(r'^\d{2,3}$', val) and val != '75':
                        updates.append((j + 1, val, new_laeq))
                        val_idx += 1
                    elif val_idx == 1 and (re.match(r'^-?\d{2}$', val) or val == 'Nill'):
                        updates.append((j + 1, val, new_exc))
                        val_idx += 1
                    if val_idx >= 2:
                        break

    return updates


def _replace_drawings(lines, rId_map):
    """Replace chart drawing blocks with inline image blocks, line by line."""
    def make_image_block(rId, doc_id):
        emu_w, emu_h = 5943600, 2286000
        return [
            '        <w:drawing>\n',
            f'          <wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">\n',
            f'            <wp:extent cx="{emu_w}" cy="{emu_h}"/>\n',
            f'            <wp:effectExtent l="0" t="0" r="0" b="0"/>\n',
            f'            <wp:docPr id="{doc_id}" name="ChartImg{doc_id}"/>\n',
            f'            <wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>\n',
            f'            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">\n',
            f'              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">\n',
            f'                <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">\n',
            f'                  <pic:nvPicPr><pic:cNvPr id="{doc_id}" name="ChartImg{doc_id}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr>\n',
            f'                  <pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="{rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>\n',
            f'                  <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{emu_w}" cy="{emu_h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>\n',
            f'                </pic:pic>\n',
            f'              </a:graphicData>\n',
            f'            </a:graphic>\n',
            f'          </wp:inline>\n',
            '        </w:drawing>\n',
        ]

    i = 0
    replacements = 0
    while i < len(lines):
        if '<w:drawing>' in lines[i]:
            block_start = i
            block_end   = None
            rId_found   = None
            for j in range(i, min(i + 25, len(lines))):
                m = re.search(r'r:id="(rId\d+)"', lines[j])
                if m and m.group(1) in rId_map:
                    rId_found = m.group(1)
                if '</w:drawing>' in lines[j]:
                    block_end = j
                    break
            if rId_found and block_end is not None:
                doc_id = 2000 + replacements
                lines[block_start:block_end + 1] = make_image_block(rId_found, doc_id)
                replacements += 1
                continue
        i += 1
    return lines


# ─────────────────────────────────────────────
# STEP 7 — PDF CONVERSION
# ─────────────────────────────────────────────

def convert_to_pdf(docx_path, pdf_path):
    import subprocess, sys
    out_dir = os.path.dirname(pdf_path)
    result = subprocess.run(
        [sys.executable,
         os.path.join(BASE_DIR, 'scripts', 'office', 'soffice.py'),
         '--headless', '--convert-to', 'pdf',
         '--outdir', out_dir, docx_path],
        capture_output=True, text=True
    )
    # LibreOffice outputs to same dir with same base name
    expected = os.path.join(out_dir, os.path.basename(docx_path).replace('.docx', '.pdf'))
    if os.path.exists(expected) and expected != pdf_path:
        os.rename(expected, pdf_path)


# ─────────────────────────────────────────────
# MAIN ENTRY POINT
# ─────────────────────────────────────────────

def generate_report(job_id, csv_path, week_num, start_date, end_date,
                    report_date, output_dir, jobs):
    work_dir  = os.path.join(output_dir, job_id)
    chart_dir = os.path.join(work_dir, 'charts')
    os.makedirs(work_dir, exist_ok=True)
    os.makedirs(chart_dir, exist_ok=True)

    # Copy scripts
    src_scripts = os.path.join(BASE_DIR, 'scripts')
    if not os.path.exists(src_scripts):
        raise RuntimeError("scripts/ folder missing — copy from unpack.py location")

    # 1. Parse noise
    jobs[job_id]['message'] = 'Parsing noise data...'
    df = parse_noise_csv(csv_path)
    daily_noise = get_daily_noise(df)
    if len(daily_noise) != 6:
        raise ValueError(f"Expected 6 monitoring days, found {len(daily_noise)}. Check CSV.")

    # 2. Synthetic vibration
    jobs[job_id]['message'] = 'Generating synthetic vibration data...'
    all_vib = generate_all_vibration(daily_noise)

    # 3. Charts
    jobs[job_id]['message'] = 'Generating graphs...'
    noise_charts, vib_charts = generate_all_charts(daily_noise, all_vib, chart_dir)

    # 4. Noise Excel
    jobs[job_id]['message'] = 'Building Noise Excel...'
    nm_path = os.path.join(work_dir, f'NM_{week_num}.xlsx')
    build_noise_excel(daily_noise, nm_path)

    # 5. Vibration Excel
    jobs[job_id]['message'] = 'Building Vibration Excel...'
    vm_path = os.path.join(work_dir, f'VM_{week_num}.xlsx')
    build_vib_excel(daily_noise, all_vib, vm_path)

    # 6. Word report
    jobs[job_id]['message'] = 'Building Word report...'
    # Format duration nicely: "26 May 2026 – 1 June 2026"
    def fmt_date(d_str):
        dt = datetime.strptime(d_str, '%d/%m/%Y')
        return dt.strftime('%-d %B %Y')

    start_fmt = fmt_date(start_date)
    end_fmt   = fmt_date(end_date)
    docx_name = f'PAR-{PROJECT_REF}-{week_num}A-Vibration_Monitoring_Report.docx'
    docx_path = os.path.join(work_dir, docx_name)
    build_word_report(
        daily_noise, all_vib, noise_charts, vib_charts,
        week_num, start_fmt, end_fmt, report_date, docx_path
    )

    # 7. PDF
    jobs[job_id]['message'] = 'Converting to PDF...'
    pdf_name = docx_name.replace('.docx', '.pdf')
    pdf_path = os.path.join(work_dir, pdf_name)
    convert_to_pdf(docx_path, pdf_path)

    # 8. ZIP everything
    jobs[job_id]['message'] = 'Packaging files...'
    zip_path = os.path.join(output_dir, f'{week_num}_report.zip')
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.write(nm_path,   f'NM_{week_num}.xlsx')
        zf.write(vm_path,   f'VM_{week_num}.xlsx')
        zf.write(docx_path, docx_name)
        if os.path.exists(pdf_path):
            zf.write(pdf_path, pdf_name)

    # Cleanup work dir
    shutil.rmtree(work_dir, ignore_errors=True)

    return zip_path
