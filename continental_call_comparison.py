import sys
import psycopg2
import pandas as pd
from datetime import date

conn = psycopg2.connect(
    host='34.93.65.151', port=5432,
    dbname='continental-pilot', user='postgres',
    password=')IKS]x2fkTk7Uj6i'
)
cur = conn.cursor()

# Date range: optional CLI args -> python continental_call_comparison.py START END
# START/END are inclusive, format YYYY-MM-DD. Defaults to 2026-05-25 .. today.
START_DATE = sys.argv[1] if len(sys.argv) > 1 else '2026-05-25'  # oldest call_date in patient_call_records
END_DATE   = sys.argv[2] if len(sys.argv) > 2 else date.today().strftime('%Y-%m-%d')
EXCLUDE    = {'Admin User', 'Unknown', ''}

# ── helpers ──────────────────────────────────────────────────────────────────
def norm_phone(p):
    if not p: return None
    p = str(p).strip().replace(' ', '').replace('-', '')
    if p.startswith('+91'):              p = p[3:]
    elif p.startswith('91') and len(p) == 12: p = p[2:]
    if len(p) == 10 and p.isdigit() and p not in ('0000000000','1231231234'):
        return p
    return None

def uniq_pids(series):
    return len(set(str(v) for v in series if v and str(v) not in ('None','nan','')))

# ── users ─────────────────────────────────────────────────────────────────────
cur.execute("""
    SELECT id,
           TRIM(CONCAT(COALESCE(first_name,''),' ',COALESCE(last_name,''))) AS name,
           phone, COALESCE(email,'') AS email
    FROM users
""")
phone2name, id2name, id2email = {}, {}, {}
for uid, name, phone, email in cur.fetchall():
    id2name[uid]  = name
    id2email[uid] = email
    np = norm_phone(phone)
    if np: phone2name[np] = name

def get_email(name, uid=None):
    email = id2email.get(uid, '') if uid else ''
    if not email:
        for i, n in id2name.items():
            if n == name:
                email = id2email.get(i, '')
                break
    return email

# ── resolve PCR agent → (full_name, email) ───────────────────────────────────
def resolve_pcr(agent_number, agent_name):
    np = norm_phone(agent_number)
    if np and np in phone2name:
        nm = phone2name[np]
        return nm, get_email(nm)
    nm = (agent_name or '').strip()
    if not nm: return 'Unknown', ''
    for uid, name in id2name.items():
        if nm.lower() == name.lower():
            return name, get_email(name, uid)
    for uid, name in id2name.items():
        if nm.lower() in [w.lower() for w in name.split()]:
            return name, get_email(name, uid)
    return nm, ''

# ── RAW: call_history ─────────────────────────────────────────────────────────
cur.execute("""
    SELECT
        ch.created_at::date AS dt,
        u.id                AS uid,
        TRIM(CONCAT(COALESCE(u.first_name,''),' ',COALESCE(u.last_name,''))) AS agent_name,
        ch.patient_id::text AS patient_id,
        p.name              AS patient_name,
        p.phone             AS patient_phone,
        ch.call_status,
        ch.call_reason,
        ch.created_at       AS ts
    FROM call_history ch
    JOIN users u ON ch.created_by_id = u.id
    LEFT JOIN patients p ON ch.patient_id = p.id
    WHERE ch.created_at::date >= %s AND ch.created_at::date <= %s
    ORDER BY dt, agent_name, ch.created_at
""", (START_DATE, END_DATE))
df_ch_raw = pd.DataFrame(cur.fetchall(), columns=[
    'Date','uid','Agent Name','Patient ID','Patient Name',
    'Patient Phone','Call Status','Call Reason','Timestamp'
])
df_ch_raw['Agent'] = df_ch_raw['Agent Name']
df_ch_raw['Email'] = df_ch_raw.apply(lambda r: get_email(r['Agent Name'], r['uid']), axis=1)
df_ch_raw = df_ch_raw[~df_ch_raw['Agent'].isin(EXCLUDE)].reset_index(drop=True)

# ── RAW: patient_call_records ─────────────────────────────────────────────────
cur.execute("""
    SELECT
        pcr.call_date                  AS call_date,
        pcr.created_at::date           AS created_date,
        COALESCE(pcr.agent_number,'')  AS agent_number,
        COALESCE(pcr.agent_name,'')    AS agent_name_pcr,
        pcr.patient_id::text           AS patient_id,
        COALESCE(p.name,'')            AS patient_name,
        pcr.matched_phone              AS patient_phone,
        pcr.status                     AS call_status,
        pcr.direction,
        pcr.call_duration,
        pcr.provider_end_stamp         AS ts
    FROM patient_call_records pcr
    LEFT JOIN patients p ON pcr.patient_id = p.id
    WHERE (pcr.call_date >= %s AND pcr.call_date <= %s)
       OR (pcr.created_at::date >= %s AND pcr.created_at::date <= %s)
    ORDER BY pcr.call_date, pcr.agent_name, pcr.provider_end_stamp
""", (START_DATE, END_DATE, START_DATE, END_DATE))
df_pcr_raw = pd.DataFrame(cur.fetchall(), columns=[
    'Call Date','Created Date','Agent Number (PCR)','Agent Name (PCR)',
    'Patient ID','Patient Name','Patient Phone',
    'Call Status','Direction','Call Duration (sec)','Timestamp'
])
conn.close()

df_pcr_raw[['Agent','Email']] = df_pcr_raw.apply(
    lambda r: pd.Series(resolve_pcr(r['Agent Number (PCR)'], r['Agent Name (PCR)'])), axis=1
)
df_pcr_raw = df_pcr_raw[~df_pcr_raw['Agent'].isin(EXCLUDE)].reset_index(drop=True)

# ── helper: build day-wise unique-patient comparison ─────────────────────────
def build_daywise(ch_date_col, pcr_date_col, ch_df, pcr_df):
    """
    ch_date_col  : column in ch_df to group by (always 'Date')
    pcr_date_col : 'Call Date' or 'Created Date' from pcr_df
    Returns merged df with columns: Date, Agent, CH_Uniq, PCR_Uniq
    """
    ch_g = (
        ch_df.groupby([ch_date_col, 'Agent', 'Email'])['Patient ID']
        .agg(uniq_pids).reset_index()
        .rename(columns={'Patient ID': 'Unique Patients (Call History)', ch_date_col: 'Date'})
    )
    _pd = pd.to_datetime(pcr_df[pcr_date_col]).dt.date
    pcr_sub = pcr_df[(_pd >= pd.to_datetime(START_DATE).date()) &
                     (_pd <= pd.to_datetime(END_DATE).date())].copy()
    pcr_sub['_date'] = pd.to_datetime(pcr_sub[pcr_date_col]).dt.date
    pcr_g = (
        pcr_sub.groupby(['_date', 'Agent', 'Email'])['Patient ID']
        .agg(uniq_pids).reset_index()
        .rename(columns={'Patient ID': 'Unique Patients (Call Recordings)', '_date': 'Date'})
    )
    merged = pd.merge(ch_g, pcr_g, on=['Date','Agent','Email'], how='outer')
    merged['Email'] = merged['Email'].fillna('')
    merged['Unique Patients (Call History)']    = merged['Unique Patients (Call History)'].fillna(0).astype(int)
    merged['Unique Patients (Call Recordings)'] = merged['Unique Patients (Call Recordings)'].fillna(0).astype(int)
    merged['_sort'] = pd.to_datetime(merged['Date'])
    merged = merged.sort_values(['_sort','Agent']).drop(columns='_sort').reset_index(drop=True)
    return merged

# Day-wise by call_date (CH created_at vs PCR call_date)
df_by_calldate = build_daywise('Date', 'Call Date', df_ch_raw, df_pcr_raw)

# Day-wise by created_at (CH created_at vs PCR created_at)
df_by_createddate = build_daywise('Date', 'Created Date', df_ch_raw, df_pcr_raw)

# Agent totals (unique across all days — not sum of daily uniques)
def build_agent_total(ch_df, pcr_df):
    ch_g = (
        ch_df.groupby(['Agent','Email'])['Patient ID']
        .agg(uniq_pids).reset_index()
        .rename(columns={'Patient ID': 'Unique Patients (Call History)'})
    )
    pcr_g = (
        pcr_df.groupby(['Agent','Email'])['Patient ID']
        .agg(uniq_pids).reset_index()
        .rename(columns={'Patient ID': 'Unique Patients (Call Recordings)'})
    )
    merged = pd.merge(ch_g, pcr_g, on=['Agent','Email'], how='outer')
    merged['Email'] = merged['Email'].fillna('')
    merged['Unique Patients (Call History)']    = merged['Unique Patients (Call History)'].fillna(0).astype(int)
    merged['Unique Patients (Call Recordings)'] = merged['Unique Patients (Call Recordings)'].fillna(0).astype(int)
    merged = merged.sort_values('Unique Patients (Call History)', ascending=False).reset_index(drop=True)
    total = pd.DataFrame([{
        'Agent': 'TOTAL', 'Email': '',
        'Unique Patients (Call History)': merged['Unique Patients (Call History)'].sum(),
        'Unique Patients (Call Recordings)': merged['Unique Patients (Call Recordings)'].sum(),
    }])
    return pd.concat([merged, total], ignore_index=True)

df_agent_total = build_agent_total(df_ch_raw, df_pcr_raw)

# ── sheet builder ─────────────────────────────────────────────────────────────
def make_day_rows(df):
    rows = []
    for dt in sorted(df['Date'].unique()):
        block = df[df['Date'] == dt]
        label = pd.Timestamp(dt).strftime('%d-%b-%Y (%a)')
        for _, r in block.iterrows():
            rows.append({
                'Date': label,
                'Agent': r['Agent'],
                'Email': r.get('Email', ''),
                'Unique Patients (Call History)':    r['Unique Patients (Call History)'],
                'Unique Patients (Call Recordings)': r['Unique Patients (Call Recordings)'],
            })
        rows.append({
            'Date': label,
            'Agent': '── Day Total ──',
            'Email': '',
            'Unique Patients (Call History)':    int(block['Unique Patients (Call History)'].sum()),
            'Unique Patients (Call Recordings)': int(block['Unique Patients (Call Recordings)'].sum()),
        })
    return rows

rows_calldate    = make_day_rows(df_by_calldate)
rows_createddate = make_day_rows(df_by_createddate)

# ── export ────────────────────────────────────────────────────────────────────
out_file = f'Continental_CallHistory_vs_Recordings_{START_DATE}_to_{END_DATE}_v8.xlsx'

with pd.ExcelWriter(out_file, engine='xlsxwriter') as writer:
    wb = writer.book
    hdr    = wb.add_format({'bold':True,'bg_color':'#1F4E79','font_color':'white','border':1,'align':'center','valign':'vcenter','text_wrap':True})
    cell   = wb.add_format({'border':1})
    num    = wb.add_format({'border':1,'num_format':'#,##0','align':'right'})
    dtot   = wb.add_format({'bold':True,'italic':True,'bg_color':'#E2EFDA','border':1})
    dtot_n = wb.add_format({'bold':True,'italic':True,'bg_color':'#E2EFDA','border':1,'num_format':'#,##0','align':'right'})
    gtot   = wb.add_format({'bold':True,'bg_color':'#D9E1F2','border':1})
    gtot_n = wb.add_format({'bold':True,'bg_color':'#D9E1F2','border':1,'num_format':'#,##0','align':'right'})
    tfmt   = wb.add_format({'bold':True,'font_size':12,'font_color':'#1F4E79'})

    def write_daywise(ws, title, rows):
        ws.write(0, 0, title, tfmt)
        ws.set_row(1, 35)
        cols = ['Date','Agent','Email','Unique Patients (Call History)','Unique Patients (Call Recordings)']
        for ci, h in enumerate(cols): ws.write(1, ci, h, hdr)
        ws.set_column(0, 0, 18)
        ws.set_column(1, 1, 32)
        ws.set_column(2, 2, 30)
        ws.set_column(3, 4, 28)
        for ri, row in enumerate(rows):
            is_dt = str(row.get('Agent','')).startswith('──')
            f, nf = (dtot, dtot_n) if is_dt else (cell, num)
            ws.write(ri+2, 0, row['Date'],  f)
            ws.write(ri+2, 1, row['Agent'], f)
            ws.write(ri+2, 2, row.get('Email',''), f)
            ws.write(ri+2, 3, row['Unique Patients (Call History)'],    nf)
            ws.write(ri+2, 4, row['Unique Patients (Call Recordings)'], nf)

    def write_agent(ws, title, df):
        ws.write(0, 0, title, tfmt)
        ws.set_row(1, 35)
        cols = ['Agent','Email','Unique Patients (Call History)','Unique Patients (Call Recordings)']
        for ci, h in enumerate(cols): ws.write(1, ci, h, hdr)
        ws.set_column(0, 0, 32)
        ws.set_column(1, 1, 30)
        ws.set_column(2, 3, 28)
        for ri, row in df.iterrows():
            is_tot = row['Agent'] == 'TOTAL'
            f, nf = (gtot, gtot_n) if is_tot else (cell, num)
            ws.write(ri+2, 0, row['Agent'],                              f)
            ws.write(ri+2, 1, row.get('Email',''),                       f)
            ws.write(ri+2, 2, row['Unique Patients (Call History)'],     nf)
            ws.write(ri+2, 3, row['Unique Patients (Call Recordings)'],  nf)

    def write_raw(ws, title, df, col_widths):
        ws.write(0, 0, title, tfmt)
        ws.set_row(1, 35)
        cols = list(df.columns)
        for ci, h in enumerate(cols):
            ws.write(1, ci, h, hdr)
        for ci, w in enumerate(col_widths):
            ws.set_column(ci, ci, w)
        for ri, row_data in df.iterrows():
            for ci, h in enumerate(cols):
                val = row_data[h]
                if hasattr(val, 'strftime'): val = str(val)
                elif val is None or (isinstance(val, float) and pd.isna(val)): val = ''
                ws.write(ri+2, ci, val, cell)

    # ── Sheet 1: Day-wise by Call Date ───────────────────────────────────────
    ws1 = wb.add_worksheet('By Call Date')
    writer.sheets['By Call Date'] = ws1
    write_daywise(ws1,
        f'Unique Patients — by Call Date (CH: created_at date | PCR: call_date) [{START_DATE} to {END_DATE}]',
        rows_calldate)

    # ── Sheet 2: Day-wise by Created Date ────────────────────────────────────
    ws2 = wb.add_worksheet('By Created Date')
    writer.sheets['By Created Date'] = ws2
    write_daywise(ws2,
        f'Unique Patients — by Created Date (both CH & PCR: created_at date) [{START_DATE} to {END_DATE}]',
        rows_createddate)

    # ── Sheet 3: Agent Total ──────────────────────────────────────────────────
    ws3 = wb.add_worksheet('Agent Total')
    writer.sheets['Agent Total'] = ws3
    write_agent(ws3,
        f'Unique Patients — Agent Total (all days combined) [{START_DATE} to {END_DATE}]',
        df_agent_total)

    # ── Sheet 4: Raw Call History ─────────────────────────────────────────────
    raw_ch_out = df_ch_raw[['Date','Agent','Email','Patient ID','Patient Name','Patient Phone',
                             'Call Status','Call Reason','Timestamp']].copy()
    raw_ch_out['Date'] = raw_ch_out['Date'].apply(
        lambda d: pd.Timestamp(d).strftime('%d-%b-%Y') if d else '')
    ws4 = wb.add_worksheet('Raw - Call History')
    writer.sheets['Raw - Call History'] = ws4
    write_raw(ws4, f'Raw Call History [{START_DATE} to {END_DATE}]',
              raw_ch_out, [14, 32, 30, 38, 25, 15, 18, 18, 22])

    # ── Sheet 5: Raw Call Recordings ─────────────────────────────────────────
    raw_pcr_out = df_pcr_raw[['Call Date','Created Date','Agent','Email','Agent Name (PCR)',
                               'Agent Number (PCR)','Patient ID','Patient Name',
                               'Patient Phone','Call Status','Direction',
                               'Call Duration (sec)','Timestamp']].copy()
    raw_pcr_out['Call Date']    = raw_pcr_out['Call Date'].apply(
        lambda d: pd.Timestamp(d).strftime('%d-%b-%Y') if d else '')
    raw_pcr_out['Created Date'] = raw_pcr_out['Created Date'].apply(
        lambda d: pd.Timestamp(d).strftime('%d-%b-%Y') if d else '')
    ws5 = wb.add_worksheet('Raw - Call Recordings')
    writer.sheets['Raw - Call Recordings'] = ws5
    write_raw(ws5, f'Raw Call Recordings [{START_DATE} to {END_DATE}]',
              raw_pcr_out, [14, 14, 32, 30, 25, 18, 38, 25, 15, 14, 12, 18, 22])

print(f'Saved: {out_file}')
