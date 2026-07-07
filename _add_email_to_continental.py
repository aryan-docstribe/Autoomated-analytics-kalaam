import psycopg2
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from copy import copy
import shutil, os

# ── fetch name → email map ────────────────────────────────────────────────────
conn = psycopg2.connect(host='34.93.65.151', port=5432, dbname='continental-pilot',
                        user='postgres', password=')IKS]x2fkTk7Uj6i')
cur = conn.cursor()
cur.execute("""
    SELECT TRIM(CONCAT(COALESCE(first_name,''),' ',COALESCE(last_name,''))) AS name,
           COALESCE(email,'') AS email
    FROM users
""")
name2email = {name: email for name, email in cur.fetchall()}
conn.close()

IN_FILE  = 'continental analysis.xlsx'
OUT_FILE = 'continental analysis_v2.xlsx'

# backup
shutil.copy(IN_FILE, IN_FILE.replace('.xlsx', '_backup.xlsx'))

wb = openpyxl.load_workbook(IN_FILE)

def copy_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font      = copy(src_cell.font)
        dst_cell.fill      = copy(src_cell.fill)
        dst_cell.border    = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format

for ws in wb.worksheets:
    # find which column has "Agent" header (row 1 or row 2)
    agent_col = None
    header_row = None
    for r in range(1, 4):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.strip().lower() in ('agent', 'agent (resolved)'):
                agent_col  = c
                header_row = r
                break
        if agent_col:
            break

    if not agent_col:
        print(f'  Skipping sheet "{ws.title}" — no Agent column found')
        continue

    email_col = agent_col + 1

    # shift all columns from email_col rightward by 1
    for col in range(ws.max_column, email_col - 1, -1):
        for row in range(1, ws.max_row + 1):
            src = ws.cell(row, col)
            dst = ws.cell(row, col + 1)
            dst.value = src.value
            copy_style(src, dst)
            src.value = None

    # set column width for new email column (copy from agent col width)
    agent_col_letter  = openpyxl.utils.get_column_letter(agent_col)
    email_col_letter  = openpyxl.utils.get_column_letter(email_col)
    if agent_col_letter in ws.column_dimensions:
        ws.column_dimensions[email_col_letter].width = 30
    else:
        ws.column_dimensions[email_col_letter].width = 30

    # write Email header (copy style from Agent header)
    hdr_src  = ws.cell(header_row, agent_col)
    hdr_dst  = ws.cell(header_row, email_col)
    hdr_dst.value = 'Email'
    copy_style(hdr_src, hdr_dst)

    # fill email values for all data rows
    for row in range(header_row + 1, ws.max_row + 1):
        agent_val = ws.cell(row, agent_col).value
        if not agent_val or not isinstance(agent_val, str):
            continue
        agent_name = agent_val.strip()
        email = name2email.get(agent_name, '')
        cell = ws.cell(row, email_col)
        cell.value = email
        # copy text style from agent cell (border/fill) but keep font normal
        copy_style(ws.cell(row, agent_col), cell)

    print(f'  Done: "{ws.title}" — email inserted at col {email_col_letter}')

wb.save(OUT_FILE)
print(f'\nSaved: {OUT_FILE}')
