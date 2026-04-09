"""
MAX GGN Raw Data Analysis
Generates analytical sheets: Revenue Band, Department Wise, Risk Band, Patient Classification
"""

import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_FILE = "MAX GGN raw data.xlsx"
OUTPUT_FILE = "MAX GGN raw data.xlsx"

COLORS = {
    'dark_blue': '1F4E78',
    'light_blue': 'D6E4F5',
    'green': '70AD47',
    'light_green': 'C6E0B4',
    'red': 'C00000',
    'orange': 'FFC000',
    'yellow': 'FFF2CC',
    'white': 'FFFFFF',
    'black': '000000',
    'gray': 'D9D9D9',
    'peach': 'FCE4D6',
    'purple': '7030A0',
    'light_purple': 'E2BFEE',
}

# ---------------------------------------------------------------------------
# Revenue estimation by specialisation + admission type
# ---------------------------------------------------------------------------
# Isadmission: 1 = Admission required (confirmed surgical/IP)
#              3 = Admission required after Diagnosis (potential, needs workup)

REVENUE_MAP_ADMISSION_REQUIRED = {
    # Specialisation → estimated revenue range when admission IS required
    'Medical Oncology': ('Premium', '3L+'),
    'Surgical Oncology': ('Premium', '3L+'),
    'Cardiologist': ('High', '1.5L-3L'),
    'Spinal Surgeons': ('High', '1.5L-3L'),
    'Nephrologist': ('High', '1L-3L'),
    'Neurologist': ('High', '1L-2.5L'),
    'Minimal Access Metabolic Bariatric Surgery': ('High', '1.5L-3L'),
    'Maxilofacial Surgery': ('High', '1L-2L'),
    'Plastic Surgeon': ('High', '1L-2.5L'),
    'General Surgeon.': ('Medium', '50K-1.5L'),
    'Urologist': ('Medium', '50K-1.5L'),
    'Orthopedics': ('High', '1L-2.5L'),
    'E N T Specialist': ('Medium', '50K-1.5L'),
    'Obs. And Gyn.': ('Medium', '50K-1.5L'),
    'Pulmonologist': ('Medium', '50K-1L'),
    'Internal Medicine': ('Medium', '30K-1L'),
    'Paediatrician': ('Medium', '30K-80K'),
    'Paediatric Surgeon': ('High', '1L-2L'),
    'Gastroenterology And Hepatology': ('Medium', '50K-1.5L'),
    'Endocrinologist': ('Low', '10K-30K'),
    'Dermatologist': ('Low', '10K-30K'),
    'Psychiatrist': ('Low', '10K-30K'),
    'Psychologist.': ('Low', '10K-20K'),
    'Dentist': ('Low', '10K-30K'),
    'Paediatric Endocrinologist': ('Low', '10K-30K'),
    'Consultant - Critical Care Medicine': ('High', '1L-3L'),
    'General & Laproscopic Surgeon': ('Medium', '50K-1.5L'),
    'Max Institute of Muskuloskeletal Sciences & Ortho': ('High', '1L-2.5L'),
}

REVENUE_MAP_AFTER_DIAGNOSIS = {
    # Lower estimates when admission is "after diagnosis" (may not convert)
    'Medical Oncology': ('High', '1L-3L'),
    'Surgical Oncology': ('High', '1L-3L'),
    'Cardiologist': ('Medium', '50K-1.5L'),
    'Spinal Surgeons': ('Medium', '50K-1.5L'),
    'Nephrologist': ('Medium', '50K-1.5L'),
    'Neurologist': ('Medium', '50K-1L'),
    'Minimal Access Metabolic Bariatric Surgery': ('Medium', '50K-1.5L'),
    'Maxilofacial Surgery': ('Medium', '50K-1L'),
    'Plastic Surgeon': ('Medium', '50K-1L'),
    'General Surgeon.': ('Low', '20K-80K'),
    'Urologist': ('Low', '20K-80K'),
    'Orthopedics': ('Medium', '50K-1.5L'),
    'E N T Specialist': ('Low', '20K-80K'),
    'Obs. And Gyn.': ('Low', '20K-80K'),
    'Pulmonologist': ('Low', '15K-50K'),
    'Internal Medicine': ('Low', '10K-50K'),
    'Paediatrician': ('Low', '10K-40K'),
    'Paediatric Surgeon': ('Medium', '50K-1L'),
    'Gastroenterology And Hepatology': ('Low', '20K-80K'),
    'Endocrinologist': ('Low', '5K-20K'),
    'Dermatologist': ('Low', '5K-20K'),
    'Psychiatrist': ('Low', '5K-15K'),
    'Psychologist.': ('Low', '5K-15K'),
    'Dentist': ('Low', '5K-20K'),
    'Paediatric Endocrinologist': ('Low', '5K-20K'),
    'Consultant - Critical Care Medicine': ('Medium', '50K-1.5L'),
    'General & Laproscopic Surgeon': ('Low', '20K-80K'),
    'Max Institute of Muskuloskeletal Sciences & Ortho': ('Medium', '50K-1.5L'),
}

# ---------------------------------------------------------------------------
# Risk classification keywords
# ---------------------------------------------------------------------------
HIGH_RISK_KEYWORDS = [
    r'\bca\b', r'\bcancer\b', r'\bcarcinoma\b', r'\blymphoma\b', r'\bmalignant\b',
    r'\bmetasta', r'\bstage\s*[45]\b', r'\bckd\b', r'\bresection\b',
    r'\bcritical\b', r'\bsepsis\b', r'\bseptic\b', r'\bventilat',
    r'\brenal\s*failure\b', r'\bheart\s*failure\b', r'\bchf\b',
    r'\bliver\s*failure\b', r'\bmulti.?organ\b', r'\boncolog',
    r'\btumor\b', r'\btumour\b', r'\bchemotherap', r'\bradiation\b',
    r'\bdisseminat', r'\badvanced\b', r'\bpalliati',
]

MEDIUM_RISK_KEYWORDS = [
    r'\bdiabet', r'\bhypertens', r'\basthma\b', r'\bcopd\b',
    r'\bthyroid\b', r'\bepilepsy\b', r'\bseizure\b',
    r'\bstone\b', r'\bcalcul', r'\bhernia\b', r'\bfracture\b',
    r'\bpneumonia\b', r'\binfection\b', r'\bbph\b',
    r'\bpolyp\b', r'\bcyst\b', r'\bfibroid\b', r'\bnodule\b',
    r'\bsinusitis\b', r'\bdeviat', r'\bsurgery\b', r'\bsurgical\b',
    r'\blaparoscop', r'\bendoscop',
]

# Chronic disease keywords
CHRONIC_KEYWORDS = [
    r'\bdiabet', r'\bckd\b', r'\bchronic\b', r'\bhypertens',
    r'\basthma\b', r'\bcopd\b', r'\bthyroid\b', r'\bepilepsy\b',
    r'\brenal\b', r'\bnephropath', r'\bcardio', r'\bheart\b',
    r'\bliver\b', r'\bcirrho', r'\barthriti', r'\bautoimmun',
    r'\boncolog', r'\bcancer\b', r'\bcarcinoma\b', r'\blymphoma\b',
    r'\bmalignant\b', r'\btumor\b', r'\btumour\b',
]

SURGICAL_KEYWORDS = [
    r'\bsurgery\b', r'\bsurgical\b', r'\bexcision\b', r'\bresection\b',
    r'\bplasty\b', r'\bectomy\b', r'\botomy\b', r'\bscopy\b',
    r'\blaparoscop', r'\bendoscop', r'\bhernioplasty\b',
    r'\bfess\b', r'\bturbinoplasty\b', r'\bseptoplasty\b',
    r'\bcircumcision\b', r'\bbiopsy\b', r'\bstent\b',
    r'\bpac\b', r'\bunder\s*ga\b', r'\bspinal\b.*\bfusion\b',
]


def classify_revenue(row):
    spec = str(row.get('Specialisation', '')).strip()
    adm = row.get('Isadmission', 3)

    if adm == 1:
        band, est = REVENUE_MAP_ADMISSION_REQUIRED.get(spec, ('Medium', '30K-1L'))
    else:
        band, est = REVENUE_MAP_AFTER_DIAGNOSIS.get(spec, ('Low', '10K-50K'))

    # Boost if PAC is present (confirmed surgical)
    if pd.notna(row.get('PAC')) and str(row['PAC']).strip():
        if band == 'Low':
            band, est = 'Medium', '50K-1L'
        elif band == 'Medium':
            band, est = 'High', '1L-2L'

    return pd.Series({'Revenue_Band': band, 'Est_Revenue_Range': est})


def _text_blob(row):
    """Combine all text fields for keyword matching."""
    fields = ['provisionaldiagnosis', 'clinicalnotes', 'otheradvice',
              'vitalremarks', 'PAC', 'phycicalremarks', 'ChiefRemarks']
    parts = []
    for f in fields:
        v = row.get(f)
        if pd.notna(v):
            parts.append(str(v))
    return ' '.join(parts).lower()


def classify_risk(row):
    blob = _text_blob(row)
    for kw in HIGH_RISK_KEYWORDS:
        if re.search(kw, blob):
            return 'High'
    for kw in MEDIUM_RISK_KEYWORDS:
        if re.search(kw, blob):
            return 'Medium'
    return 'Low'


def classify_patient_type(row):
    blob = _text_blob(row)
    is_surgical = False
    is_chronic = False

    # Check PAC first — definitive surgical indicator
    if pd.notna(row.get('PAC')) and str(row['PAC']).strip():
        is_surgical = True

    for kw in SURGICAL_KEYWORDS:
        if re.search(kw, blob):
            is_surgical = True
            break

    for kw in CHRONIC_KEYWORDS:
        if re.search(kw, blob):
            is_chronic = True
            break

    if is_surgical and is_chronic:
        return 'Surgical + Chronic'
    elif is_surgical:
        return 'Surgical'
    elif is_chronic:
        return 'Chronic'
    else:
        return 'Acute / Diagnostic'


# ---------------------------------------------------------------------------
# Excel styling helpers
# ---------------------------------------------------------------------------
def sc(cell, bg=None, fc='000000', bold=False, ah='center'):
    if bg:
        cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type='solid')
    cell.font = Font(name='Calibri', size=11, bold=bold, color=fc)
    cell.alignment = Alignment(horizontal=ah, vertical='center', wrap_text=True)
    cell.border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )


def write_header(ws, row, headers, bg=None):
    bg = bg or COLORS['dark_blue']
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=ci, value=h)
        sc(cell, bg=bg, fc=COLORS['white'], bold=True)


def write_data_row(ws, row, values, bg=None, bold=False):
    for ci, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=ci, value=v)
        sc(cell, bg=bg, fc=COLORS['black'], bold=bold, ah='center' if ci > 1 else 'left')


def auto_width(ws, col_count):
    for ci in range(1, col_count + 1):
        max_len = 0
        col_letter = get_column_letter(ci)
        for cell in ws[col_letter]:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 35)


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------
def main():
    print("Reading MAX GGN raw data...")
    df = pd.read_excel(INPUT_FILE, sheet_name='ALL')
    print(f"Loaded {len(df)} records")

    # --- Classify each patient ---
    print("Classifying patients...")
    rev = df.apply(classify_revenue, axis=1)
    df['Revenue_Band'] = rev['Revenue_Band']
    df['Est_Revenue_Range'] = rev['Est_Revenue_Range']
    df['Risk_Band'] = df.apply(classify_risk, axis=1)
    df['Patient_Type'] = df.apply(classify_patient_type, axis=1)

    # Parse age number
    df['age_num'] = df['age'].apply(lambda x: int(re.search(r'\d+', str(x)).group()) if re.search(r'\d+', str(x)) else 0)

    # --- Load existing workbook, add new sheets ---
    print("Generating analysis sheets...")
    wb = load_workbook(INPUT_FILE)

    # Remove old analysis sheets if they exist
    for sname in ['Revenue Band Analysis', 'Department Wise', 'Risk Band Analysis', 'Patient Classification']:
        if sname in wb.sheetnames:
            del wb[sname]

    # ===================================================================
    # SHEET 1: Revenue Band Analysis
    # ===================================================================
    ws1 = wb.create_sheet('Revenue Band Analysis')

    # Summary table
    row = 1
    ws1.merge_cells('A1:F1')
    ws1['A1'] = 'Revenue Band — Patient Distribution (Max Gurugram)'
    sc(ws1['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws1.row_dimensions[1].height = 30
    row = 2

    band_order = ['Premium', 'High', 'Medium', 'Low']
    band_colors = {'Premium': COLORS['purple'], 'High': COLORS['red'], 'Medium': COLORS['orange'], 'Low': COLORS['light_green']}
    band_fc = {'Premium': COLORS['white'], 'High': COLORS['white'], 'Medium': COLORS['black'], 'Low': COLORS['black']}

    write_header(ws1, row, ['Revenue Band', 'Est Revenue Range', 'Patient Count', '% of Total',
                            'Admission Required', 'After Diagnosis'])
    row = 3

    total = len(df)
    for band in band_order:
        bdf = df[df['Revenue_Band'] == band]
        count = len(bdf)
        pct = f"{round(count/total*100, 1)}%"
        adm_req = len(bdf[bdf['Isadmission'] == 1])
        after_diag = len(bdf[bdf['Isadmission'] == 3])
        ws1.cell(row=row, column=1, value=band)
        sc(ws1.cell(row=row, column=1), bg=band_colors[band], fc=band_fc[band], bold=True)
        for ci, v in enumerate(['-', count, pct, adm_req, after_diag], 2):
            cell = ws1.cell(row=row, column=ci, value=v)
            sc(cell)
        row += 1

    # Total row
    write_data_row(ws1, row, ['TOTAL', '-', total, '100%',
                              len(df[df['Isadmission'] == 1]),
                              len(df[df['Isadmission'] == 3])],
                   bg=COLORS['gray'], bold=True)
    row += 2

    # Detailed patient list by revenue band
    ws1.merge_cells(f'A{row}:F{row}')
    ws1[f'A{row}'] = 'Patient-wise Revenue Classification'
    sc(ws1[f'A{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    row += 1

    detail_headers = ['Registration No', 'Patient Name', 'Specialisation', 'Doctor',
                      'Revenue Band', 'Est Revenue', 'Admission Type', 'Diagnosis']
    write_header(ws1, row, detail_headers)
    row += 1

    for _, r in df.sort_values(['Revenue_Band'], key=lambda x: x.map({'Premium': 0, 'High': 1, 'Medium': 2, 'Low': 3})).iterrows():
        diag = str(r.get('provisionaldiagnosis', '') or '')[:80]
        adm_type = 'Admission Required' if r['Isadmission'] == 1 else 'After Diagnosis'
        vals = [r['registrationno'], r['PatientName'], r['Specialisation'],
                r['DoctorName'], r['Revenue_Band'], r['Est_Revenue_Range'], adm_type, diag]
        bg = band_colors.get(r['Revenue_Band'])
        for ci, v in enumerate(vals, 1):
            cell = ws1.cell(row=row, column=ci, value=v)
            if ci == 5:
                sc(cell, bg=bg, fc=band_fc.get(r['Revenue_Band'], COLORS['black']), bold=True)
            else:
                sc(cell, ah='left' if ci <= 4 or ci == 8 else 'center')
        row += 1

    auto_width(ws1, 8)

    # ===================================================================
    # SHEET 2: Department Wise Analysis
    # ===================================================================
    ws2 = wb.create_sheet('Department Wise')

    row = 1
    ws2.merge_cells('A1:G1')
    ws2['A1'] = 'Department (Specialisation) Wise Patient Distribution — Max Gurugram'
    sc(ws2['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws2.row_dimensions[1].height = 30
    row = 2

    write_header(ws2, row, ['Department', 'Total Patients', '% of Total',
                            'Admission Required', 'After Diagnosis',
                            'Avg Age', 'Top Doctor'])
    row = 3

    dept_stats = df.groupby('Specialisation').agg(
        count=('registrationno', 'count'),
        adm_req=('Isadmission', lambda x: (x == 1).sum()),
        after_diag=('Isadmission', lambda x: (x == 3).sum()),
        avg_age=('age_num', 'mean'),
        top_doc=('DoctorName', lambda x: x.value_counts().index[0] if len(x) > 0 else '-'),
    ).sort_values('count', ascending=False).reset_index()

    for _, r in dept_stats.iterrows():
        pct = f"{round(r['count']/total*100, 1)}%"
        vals = [r['Specialisation'], int(r['count']), pct,
                int(r['adm_req']), int(r['after_diag']),
                round(r['avg_age'], 1), r['top_doc']]

        # Color top 5 departments
        bg = COLORS['light_blue'] if r['count'] >= dept_stats['count'].quantile(0.75) else None
        write_data_row(ws2, row, vals, bg=bg, bold=(bg is not None))
        row += 1

    write_data_row(ws2, row, ['TOTAL', total, '100%',
                              len(df[df['Isadmission'] == 1]),
                              len(df[df['Isadmission'] == 3]),
                              round(df['age_num'].mean(), 1), '-'],
                   bg=COLORS['gray'], bold=True)

    auto_width(ws2, 7)

    # ===================================================================
    # SHEET 3: Risk Band Analysis
    # ===================================================================
    ws3 = wb.create_sheet('Risk Band Analysis')

    row = 1
    ws3.merge_cells('A1:F1')
    ws3['A1'] = 'Risk Band — Patient Classification (Max Gurugram)'
    sc(ws3['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws3.row_dimensions[1].height = 30
    row = 2

    risk_colors = {'High': COLORS['red'], 'Medium': COLORS['orange'], 'Low': COLORS['light_green']}
    risk_fc = {'High': COLORS['white'], 'Medium': COLORS['black'], 'Low': COLORS['black']}

    write_header(ws3, row, ['Risk Band', 'Patient Count', '% of Total',
                            'Top Department', 'Admission Required', 'Avg Age'])
    row = 3

    for risk in ['High', 'Medium', 'Low']:
        rdf = df[df['Risk_Band'] == risk]
        count = len(rdf)
        pct = f"{round(count/total*100, 1)}%"
        top_dept = rdf['Specialisation'].value_counts().index[0] if len(rdf) > 0 else '-'
        adm_req = len(rdf[rdf['Isadmission'] == 1])
        avg_age = round(rdf['age_num'].mean(), 1) if len(rdf) > 0 else 0

        ws3.cell(row=row, column=1, value=risk)
        sc(ws3.cell(row=row, column=1), bg=risk_colors[risk], fc=risk_fc[risk], bold=True)
        for ci, v in enumerate([count, pct, top_dept, adm_req, avg_age], 2):
            cell = ws3.cell(row=row, column=ci, value=v)
            sc(cell)
        row += 1

    write_data_row(ws3, row, ['TOTAL', total, '100%', '-',
                              len(df[df['Isadmission'] == 1]),
                              round(df['age_num'].mean(), 1)],
                   bg=COLORS['gray'], bold=True)
    row += 2

    # Detailed risk patient list
    ws3.merge_cells(f'A{row}:F{row}')
    ws3[f'A{row}'] = 'High Risk Patients — Detailed List'
    sc(ws3[f'A{row}'], bg=COLORS['red'], fc=COLORS['white'], bold=True)
    row += 1

    write_header(ws3, row, ['Registration No', 'Patient Name', 'Age', 'Specialisation',
                            'Diagnosis', 'Revenue Band'], bg=COLORS['red'])
    row += 1

    high_risk = df[df['Risk_Band'] == 'High'].sort_values('Specialisation')
    for _, r in high_risk.iterrows():
        diag = str(r.get('provisionaldiagnosis', '') or '')[:100]
        vals = [r['registrationno'], r['PatientName'], r['age'],
                r['Specialisation'], diag, r['Revenue_Band']]
        write_data_row(ws3, row, vals)
        row += 1

    auto_width(ws3, 6)

    # ===================================================================
    # SHEET 4: Patient Classification (Chronic vs Surgical + Revenue)
    # ===================================================================
    ws4 = wb.create_sheet('Patient Classification')

    row = 1
    ws4.merge_cells('A1:G1')
    ws4['A1'] = 'Patient Classification — Chronic vs Surgical vs Acute (Max Gurugram)'
    sc(ws4['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws4.row_dimensions[1].height = 30
    row = 2

    type_colors = {
        'Surgical + Chronic': COLORS['purple'],
        'Surgical': COLORS['orange'],
        'Chronic': COLORS['peach'],
        'Acute / Diagnostic': COLORS['light_blue'],
    }
    type_fc = {
        'Surgical + Chronic': COLORS['white'],
        'Surgical': COLORS['black'],
        'Chronic': COLORS['black'],
        'Acute / Diagnostic': COLORS['black'],
    }

    write_header(ws4, row, ['Patient Type', 'Count', '% of Total',
                            'Premium Rev', 'High Rev', 'Medium Rev', 'Low Rev'])
    row = 3

    for ptype in ['Surgical + Chronic', 'Surgical', 'Chronic', 'Acute / Diagnostic']:
        tdf = df[df['Patient_Type'] == ptype]
        count = len(tdf)
        pct = f"{round(count/total*100, 1)}%"
        premium = len(tdf[tdf['Revenue_Band'] == 'Premium'])
        high = len(tdf[tdf['Revenue_Band'] == 'High'])
        medium = len(tdf[tdf['Revenue_Band'] == 'Medium'])
        low = len(tdf[tdf['Revenue_Band'] == 'Low'])

        ws4.cell(row=row, column=1, value=ptype)
        sc(ws4.cell(row=row, column=1), bg=type_colors[ptype], fc=type_fc[ptype], bold=True)
        for ci, v in enumerate([count, pct, premium, high, medium, low], 2):
            cell = ws4.cell(row=row, column=ci, value=v)
            sc(cell)
        row += 1

    write_data_row(ws4, row, ['TOTAL', total, '100%',
                              len(df[df['Revenue_Band'] == 'Premium']),
                              len(df[df['Revenue_Band'] == 'High']),
                              len(df[df['Revenue_Band'] == 'Medium']),
                              len(df[df['Revenue_Band'] == 'Low'])],
                   bg=COLORS['gray'], bold=True)
    row += 2

    # Department × Patient Type cross-tab
    ws4.merge_cells(f'A{row}:G{row}')
    ws4[f'A{row}'] = 'Department × Patient Type Cross-Tab'
    sc(ws4[f'A{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    row += 1

    write_header(ws4, row, ['Department', 'Surgical+Chronic', 'Surgical', 'Chronic',
                            'Acute/Diagnostic', 'Total', 'Revenue (Top Band)'])
    row += 1

    for dept in df['Specialisation'].value_counts().index:
        ddf = df[df['Specialisation'] == dept]
        sc_count = len(ddf[ddf['Patient_Type'] == 'Surgical + Chronic'])
        s_count = len(ddf[ddf['Patient_Type'] == 'Surgical'])
        c_count = len(ddf[ddf['Patient_Type'] == 'Chronic'])
        a_count = len(ddf[ddf['Patient_Type'] == 'Acute / Diagnostic'])
        top_band = ddf['Revenue_Band'].value_counts().index[0]
        vals = [dept, sc_count, s_count, c_count, a_count, len(ddf), top_band]
        write_data_row(ws4, row, vals)
        row += 1

    auto_width(ws4, 7)

    # Save
    wb.save(OUTPUT_FILE)
    print(f"\nAnalysis complete! Sheets added to: {OUTPUT_FILE}")
    print("Sheets: Revenue Band Analysis, Department Wise, Risk Band Analysis, Patient Classification")

    # Print summary
    print(f"\n--- SUMMARY ---")
    for band in band_order:
        c = len(df[df['Revenue_Band'] == band])
        print(f"  {band}: {c} patients ({round(c/total*100, 1)}%)")
    print()
    for risk in ['High', 'Medium', 'Low']:
        c = len(df[df['Risk_Band'] == risk])
        print(f"  {risk} Risk: {c} patients ({round(c/total*100, 1)}%)")
    print()
    for pt in ['Surgical + Chronic', 'Surgical', 'Chronic', 'Acute / Diagnostic']:
        c = len(df[df['Patient_Type'] == pt])
        print(f"  {pt}: {c} patients ({round(c/total*100, 1)}%)")


if __name__ == "__main__":
    main()
