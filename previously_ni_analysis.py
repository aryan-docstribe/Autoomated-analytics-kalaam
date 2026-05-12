r"""
Previously Not Interested — Re-assignment Analysis
==================================================

Purpose
-------
Patients flagged `previously_not_interested = TRUE` were marked Not Interested
by some agent in the past, then re-assigned. This script audits whether the
original NI tagging looks correct by comparing:

  - The agent who marked NI (from call_history.created_by_id)
  - The remarks they wrote
  - The action they recorded (call_history.meta_data->>'action' / call_reason)
  - The current state of the corresponding visit_action (workflow_status)

It flags mismatches where the remarks describe one outcome (e.g. "couldn't
reach", "patient asked to call back", "follow up next month") but the agent
tagged the call as Not Interested anyway — i.e. wrongly closed.

Output: an Excel workbook with ONE consolidated sheet containing every
previously-NI patient with ALL evidence + classification, plus a small
summary block at the top of the same sheet.
"""
import os
import re
import socket
import psycopg2
import psycopg2.extras
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()


# ----------------------------- DB ---------------------------------------- #
def get_db_connection():
    host = os.getenv('DB_HOST', 'localhost')
    port = os.getenv('DB_PORT', '5432')
    timeout = int(os.getenv('DB_CONNECT_TIMEOUT', '10'))
    sslmode = os.getenv('DB_SSLMODE')

    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            pass
    except OSError as e:
        raise ConnectionError(f"DB unreachable {host}:{port}: {e}") from e

    kwargs = dict(
        host=host, port=port, database=os.getenv('DB_NAME'),
        user=os.getenv('DB_USER'), password=os.getenv('DB_PASSWORD'),
        connect_timeout=timeout,
    )
    if sslmode:
        kwargs['sslmode'] = sslmode
    return psycopg2.connect(**kwargs)


# --------------------------- Heuristics ---------------------------------- #
# Phrases that suggest the call did NOT actually reach a "not interested"
# outcome — i.e. agent likely mis-tagged.
COULDNT_REACH_PATTERNS = [
    r"\bnot\s*reach", r"\bdidn'?t\s*reach", r"\bcouldn'?t\s*reach",
    r"\bunreachable\b", r"\bswitched\s*off\b", r"\bsw[ti]tch\s*off\b",
    r"\bphone\s*off\b", r"\bnot\s*reachable\b", r"\bnot\s*pick", r"\bdidn'?t\s*pick",
    r"\bno\s*response\b", r"\bnot\s*responding\b", r"\bringing\b",
    r"\bcall\s*not\s*connect", r"\bcall\s*disconnect", r"\bcut\s*the\s*call\b",
    r"\bbusy\b", r"\bnot\s*answer", r"\bnot\s*available\b",
    r"\bwrong\s*num", r"\binvalid\s*num", r"\bnumber\s*not\s*in\s*service\b",
]

FOLLOWUP_PATTERNS = [
    r"\bcall\s*(back|later|tomorrow|next|after)\b",
    r"\bwill\s*call\b", r"\bwill\s*come\b", r"\bwill\s*visit\b",
    r"\bfollow\s*up\b", r"\bfollow-up\b", r"\bfollowup\b",
    r"\brevert\b", r"\bget\s*back\b",
    r"\bdiscuss(ing)?\s*with\s*family\b", r"\bthink(ing)?\b",
    r"\bplann?ing\b", r"\bwill\s*decide\b", r"\bwill\s*let\s*us?\s*know\b",
    r"\bafter\s*[0-9]+\s*(day|week|month)", r"\bnext\s*(week|month)\b",
    r"\binterested\b(?!\s*not)",  # says "interested" without "not"
]

GENUINE_NI_PATTERNS = [
    r"\bnot\s*interested\b", r"\bno\s*interest\b",
    r"\bdone\s*(at|in|elsewhere|outside)\b",
    r"\bsurgery\s*(done|completed|finished)\b",
    r"\bgot\s*(it\s*)?done\b", r"\balready\s*done\b",
    r"\bgone\s*to\s*(another|other)\b",
    r"\bwent\s*to\s*(another|other|different)\s*hosp",
    r"\bother\s*hospital\b", r"\banother\s*hospital\b",
    r"\bdied\b", r"\bdeceased\b", r"\bexpired\b", r"\bpassed\s*away\b",
    r"\bdoesn'?t\s*want\b", r"\bdon'?t\s*want\b", r"\bnot\s*will(ing)?\b",
    r"\brefus", r"\bdeclin",
    r"\brecover", r"\bfine\s*now\b", r"\bfeeling\s*(better|fine|good)\b",
    r"\bcured\b", r"\bok\s*now\b", r"\bwell\s*now\b", r"\bno\s*pain\b",
    r"\bcost\b.*\bhigh\b", r"\bexpensive\b", r"\bcan'?t\s*afford\b",
    r"\bfinanc", r"\bbudget\b",
    r"\bdistance\b", r"\bfar\s*away\b", r"\bdifferent\s*city\b",
    r"\bnot\s*req(uire|d)\b", r"\bno\s*need\b",
    r"\bsecond\s*opinion\b.*\bok\b", r"\bortho.*cast\b",
]


def _match_any(patterns, text):
    if not text:
        return False
    t = text.lower()
    return any(re.search(p, t) for p in patterns)


def classify_remarks(remarks: str):
    """Return (category, reason) where category is one of:
       genuine_ni, suspected_couldnt_reach, suspected_followup,
       empty, ambiguous."""
    if not remarks or not str(remarks).strip():
        return ('empty', 'No remarks recorded')

    has_genuine = _match_any(GENUINE_NI_PATTERNS, remarks)
    has_reach = _match_any(COULDNT_REACH_PATTERNS, remarks)
    has_follow = _match_any(FOLLOWUP_PATTERNS, remarks)

    # If remarks clearly state genuine NI reason — accept even if other words present.
    if has_genuine and not (has_reach or has_follow):
        return ('genuine_ni', 'Remarks support NI outcome')
    if has_reach and not has_genuine:
        return ('suspected_couldnt_reach',
                'Remarks indicate the patient was not reached')
    if has_follow and not has_genuine:
        return ('suspected_followup',
                'Remarks indicate a follow-up/callback, not refusal')
    if has_genuine and (has_reach or has_follow):
        return ('genuine_ni', 'Mixed signals but genuine NI keyword present')
    return ('ambiguous', 'No clear NI / follow-up / unreachable phrasing')


# --------------------------- Query --------------------------------------- #
PULL_SQL = """
WITH ni_patients AS (
  SELECT id, client_uhid, name, phone, agent_id AS current_agent_id,
         workflow_status     AS current_workflow_status,
         workflow_secondary_status AS current_workflow_secondary_status,
         workflow_type, last_visit
  FROM patients
  WHERE previously_not_interested = TRUE
),
ni_calls AS (
  -- For every NI call ever logged on these patients, pick the LATEST one.
  SELECT DISTINCT ON (ch.patient_id)
         ch.patient_id,
         ch.id              AS call_id,
         ch.created_by_id   AS ni_agent_id,
         ch.call_status,
         ch.call_reason,
         ch.call_sub_reason,
         ch.remarks,
         ch.created_at      AS ni_marked_at,
         ch.meta_data
  FROM call_history ch
  JOIN ni_patients np ON np.id = ch.patient_id
  WHERE ch.call_reason IN ('not_interested','notinterested')
  ORDER BY ch.patient_id, ch.created_at DESC
)
SELECT
  np.id                  AS patient_id,
  np.client_uhid,
  np.name,
  np.phone,
  np.workflow_type,
  np.current_agent_id,
  np.current_workflow_status,
  np.current_workflow_secondary_status,
  COALESCE(np.last_visit->>'doctor_name', '')  AS doctor_name,
  COALESCE(np.last_visit->>'department', '')   AS department,
  nc.call_id,
  nc.ni_agent_id,
  nc.call_status,
  nc.call_reason,
  nc.call_sub_reason,
  nc.remarks,
  nc.ni_marked_at,
  nc.meta_data->>'task_id'    AS ni_task_id,
  nc.meta_data->>'task_name'  AS ni_task_name,
  nc.meta_data->>'action'     AS ni_action,
  nc.meta_data->>'agent_name' AS ni_agent_name_meta,
  -- Resolve current state of the visit_action they marked NI on
  va.action_type             AS task_action_type,
  va.title                   AS task_title,
  va.workflow_status         AS task_current_status,
  va.workflow_secondary_status AS task_current_sec_status,
  va.agent_id                AS task_current_agent_id,
  va.updated_at              AS task_updated_at,
  -- Resolve agent names
  ni_user.first_name || ' ' || COALESCE(ni_user.last_name,'')  AS ni_agent_name,
  ni_user.email                                                AS ni_agent_email,
  cur_user.first_name || ' ' || COALESCE(cur_user.last_name,'') AS current_agent_name,
  cur_user.email                                                AS current_agent_email
FROM ni_patients np
LEFT JOIN ni_calls nc        ON nc.patient_id = np.id
LEFT JOIN visits_actions va  ON va.id::text  = nc.meta_data->>'task_id'
LEFT JOIN users ni_user      ON ni_user.id   = nc.ni_agent_id
LEFT JOIN users cur_user     ON cur_user.id  = np.current_agent_id
ORDER BY nc.ni_marked_at DESC NULLS LAST;
"""


# --------------------------- Excel helpers ------------------------------- #
COLORS = {
    'header_bg':  '1F4E78',
    'header_fg':  'FFFFFF',
    'genuine':    'C6E0B4',  # green
    'suspected':  'F4B084',  # orange
    'empty':      'D9D9D9',  # gray
    'ambiguous':  'FFE699',  # yellow
    'alt':        'F2F2F2',
    'border':     '808080',
}

CATEGORY_FILL = {
    'genuine_ni': COLORS['genuine'],
    'suspected_couldnt_reach': COLORS['suspected'],
    'suspected_followup': COLORS['suspected'],
    'ambiguous': COLORS['ambiguous'],
    'empty': COLORS['empty'],
}

THIN = Border(
    left=Side(style='thin', color=COLORS['border']),
    right=Side(style='thin', color=COLORS['border']),
    top=Side(style='thin', color=COLORS['border']),
    bottom=Side(style='thin', color=COLORS['border']),
)


def style_header(cell):
    cell.fill = PatternFill('solid', fgColor=COLORS['header_bg'])
    cell.font = Font(bold=True, color=COLORS['header_fg'], size=11)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = THIN


def style_cell(cell, fill=None, bold=False, wrap=True, align='left'):
    if fill:
        cell.fill = PatternFill('solid', fgColor=fill)
    cell.font = Font(bold=bold, size=10)
    cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    cell.border = THIN


def autosize(ws, min_w=10, max_w=60):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        m = min_w
        for c in col:
            v = '' if c.value is None else str(c.value)
            for line in v.split('\n'):
                if len(line) > m:
                    m = len(line)
        ws.column_dimensions[letter].width = min(m + 2, max_w)


# ----------------------------- Main -------------------------------------- #
def main():
    print("Connecting to DB...")
    conn = get_db_connection()
    cur = conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
    cur.execute(PULL_SQL)
    rows = cur.fetchall()
    cur.close()
    conn.close()
    print(f"Pulled {len(rows)} previously-NI patients.")

    enriched = []
    for r in rows:
        cat, reason = classify_remarks(r.get('remarks'))

        # Cross-check: did the visit_action come back to "new" (re-opened)?
        task_status = r.get('task_current_status') or ''
        task_reopened = (task_status == 'new')

        # Did the same agent who marked NI also write a non-NI follow up?
        # (Cheap signal — full check is the remarks classifier.)

        is_mistag = cat in ('suspected_couldnt_reach', 'suspected_followup')

        enriched.append({
            **r,
            'remarks_category': cat,
            'classification_reason': reason,
            'is_suspected_mistag': is_mistag,
            'task_reopened': task_reopened,
        })

    df = pd.DataFrame(enriched)
    if df.empty:
        print("No data — exiting.")
        return

    # ---------------- Build workbook --------------------------------------
    # SINGLE SHEET with: title block + summary tables + full raw data
    wb = Workbook()
    ws = wb.active
    ws.title = "Previously NI Analysis"

    # ---- Title block ----
    ws.append(["Previously Not Interested — Re-assignment Analysis"])
    ws.cell(1, 1).font = Font(bold=True, size=14, color=COLORS['header_bg'])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)

    ws.append([f"Generated: {datetime.now().strftime('%d-%m-%Y %H:%M')}"])
    ws.append([f"Total previously-NI patients: {len(df)}",
               f"Suspected mistags: {int(df['is_suspected_mistag'].sum())}",
               f"Empty remarks: {int((df['remarks_category']=='empty').sum())}"])
    ws.append([])

    # ---- Inline classification breakdown ----
    ws.append(["Remarks Classification Breakdown"])
    ws.cell(ws.max_row, 1).font = Font(bold=True, size=12)
    ws.append(["Category", "Count", "% of Total"])
    for c in ws[ws.max_row]:
        style_header(c)
    cat_counts = df['remarks_category'].value_counts()
    for cat, count in cat_counts.items():
        ws.append([cat, int(count), f"{count/len(df)*100:.1f}%"])
        fill = CATEGORY_FILL.get(cat)
        for c in ws[ws.max_row]:
            style_cell(c, fill=fill)

    ws.append([])

    # ---- Inline agent-wise mistag table ----
    ws.append(["Agent-wise Suspected Mistags"])
    ws.cell(ws.max_row, 1).font = Font(bold=True, size=12)
    ws.append(["Agent (NI Marker)", "Email", "Total NI Marked",
               "Suspected Mistags", "Mistag Rate", "Empty Remarks"])
    for c in ws[ws.max_row]:
        style_header(c)

    agent_grp = df.groupby(['ni_agent_id', 'ni_agent_name', 'ni_agent_email'], dropna=False)
    rows_for_table = []
    for (aid, aname, aemail), g in agent_grp:
        total = len(g)
        mistag = int(g['is_suspected_mistag'].sum())
        empty = int((g['remarks_category'] == 'empty').sum())
        rate = (mistag / total * 100) if total else 0
        rows_for_table.append((aname or aid or '(unknown)', aemail or '',
                               total, mistag, rate, empty))
    rows_for_table.sort(key=lambda x: (-x[3], -x[4]))

    for name, email, total, mistag, rate, empty in rows_for_table:
        ws.append([name, email, total, mistag, f"{rate:.1f}%", empty])
        for c in ws[ws.max_row]:
            style_cell(c)

    ws.append([])
    ws.append([])

    # ---- Raw data block: every patient, every column ----
    raw_header_row_idx = ws.max_row + 1
    ws.append(["RAW DATA — Every Previously-NI Patient (one row each)"])
    ws.cell(ws.max_row, 1).font = Font(bold=True, size=12, color=COLORS['header_bg'])

    cols_full = [
        ("client_uhid", "Client UHID"),
        ("name", "Patient"),
        ("phone", "Phone"),
        ("workflow_type", "Workflow Type"),
        ("doctor_name", "Doctor"),
        ("department", "Department"),
        ("ni_agent_name", "Agent (NI Marker)"),
        ("ni_agent_email", "Agent Email"),
        ("ni_agent_name_meta", "Agent Name (meta)"),
        ("ni_marked_at", "NI Marked At"),
        ("ni_task_name", "Task Marked NI"),
        ("ni_action", "Meta Action"),
        ("call_status", "Call Status"),
        ("call_reason", "Call Reason"),
        ("call_sub_reason", "Sub Reason"),
        ("remarks", "Remarks"),
        ("remarks_category", "Remarks Classification"),
        ("classification_reason", "Classification Reason"),
        ("is_suspected_mistag", "Suspected Mistag?"),
        ("task_action_type", "Visit Action Type"),
        ("task_title", "Visit Action Title"),
        ("task_current_status", "Visit Action — Status NOW"),
        ("task_current_sec_status", "Visit Action — Sec Status NOW"),
        ("task_reopened", "Task Reopened (back to new)?"),
        ("current_agent_name", "Re-assigned To"),
        ("current_agent_email", "Re-assigned Agent Email"),
        ("current_workflow_status", "Patient Status NOW"),
        ("current_workflow_secondary_status", "Patient Sec Status NOW"),
    ]
    headers = [h for _, h in cols_full]
    ws.append(headers)
    header_row_idx = ws.max_row
    for c in ws[header_row_idx]:
        style_header(c)

    full = df.sort_values(by=['is_suspected_mistag', 'ni_agent_name'],
                          ascending=[False, True])
    for _, r in full.iterrows():
        row = []
        for k, _ in cols_full:
            v = r.get(k)
            if pd.isna(v):
                v = ''
            elif isinstance(v, bool):
                v = 'Yes' if v else 'No'
            elif hasattr(v, 'strftime'):
                v = v.strftime('%d-%m-%Y %H:%M')
            row.append(v)
        ws.append(row)
        fill = CATEGORY_FILL.get(r['remarks_category'])
        for c in ws[ws.max_row]:
            style_cell(c, fill=fill)

    # Freeze panes at the raw-data header row so it stays visible while scrolling
    ws.freeze_panes = ws.cell(header_row_idx + 1, 1)
    autosize(ws)

    out = f"Previously_NI_Analysis_{datetime.now().strftime('%d-%m-%Y_%H%M')}.xlsx"
    wb.save(out)
    print(f"\nSaved: {out}")

    # Console summary
    print("\n--- Console Summary ---")
    print(f"Total previously-NI patients   : {len(df)}")
    print("Remarks classification         :")
    for cat, n in df['remarks_category'].value_counts().items():
        print(f"   {cat:30s} : {n}")
    print(f"Suspected mistags (count)      : {int(df['is_suspected_mistag'].sum())}")
    print("Top agents by suspected mistags:")
    top = (df[df['is_suspected_mistag']]
           .groupby('ni_agent_name').size().sort_values(ascending=False).head(10))
    for name, n in top.items():
        print(f"   {name:30s} : {n}")


if __name__ == '__main__':
    main()
