"""
Continental Analysis Report Generator
Reads Continental_analysis.csv and creates:
  Sheet 1: Not Interested — all not_interested patient data with remarks
  Sheet 2: User Stats — pivot per counsellor with all metrics
"""

import pandas as pd
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_CSV = "Continental_analysis.csv"

COLORS = {
    'dark_blue': '1F4E78',
    'light_blue': 'D6E4F5',
    'light_blue_2': 'B4C7E7',
    'light_green': 'C6E0B4',
    'green': '70AD47',
    'dark_green': '548235',
    'red': 'C00000',
    'orange': 'FFC000',
    'white': 'FFFFFF',
    'black': '000000',
    'gray': 'D9D9D9',
    'peach': 'FCE4D6',
}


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


def write_row(ws, row, values, bg=None, bold=False):
    for ci, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=ci, value=v)
        sc(cell, bg=bg, fc=COLORS['black'], bold=bold, ah='left' if ci <= 3 else 'center')


def auto_width(ws, col_count):
    for ci in range(1, col_count + 1):
        col_letter = get_column_letter(ci)
        max_len = 0
        for cell in ws[col_letter]:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 40)


def _pct(num, den):
    if not den:
        return 0
    return int(((num / den) * 100) + 0.5)


def main():
    print("Reading Continental_analysis.csv...")
    df = pd.read_csv(INPUT_CSV)
    print(f"Loaded {len(df)} rows, {df['agent_first_name'].nunique()} agents")

    # Dedup: one row per (call_history_id) for call-level metrics
    call_df = df.sort_values('call_history_id').drop_duplicates(subset='call_history_id', keep='first')
    # Further dedup: one row per (patient_id) — latest call per patient
    patient_df = call_df.sort_values(['patient_id', 'call_date'], ascending=[True, False]).drop_duplicates(subset='patient_id', keep='first')

    wb = Workbook()
    wb.remove(wb.active)

    # ==================================================================
    # SHEET 1: Not Interested — full detail
    # ==================================================================
    ws1 = wb.create_sheet("Not Interested")

    ni_df = df[df['call_reason'] == 'not_interested'].copy()
    # Dedup per patient for not_interested
    ni_patients = ni_df.sort_values(['patient_id', 'call_history_id']).drop_duplicates(subset='patient_id', keep='first')

    row = 1
    ws1.merge_cells('A1:H1')
    ws1['A1'] = f"Not Interested Patients — Total: {len(ni_patients)} unique patients"
    sc(ws1['A1'], bg=COLORS['red'], fc=COLORS['white'], bold=True)
    ws1.row_dimensions[1].height = 30
    row = 2

    headers = ['Patient ID', 'Counsellor', 'Call Date', 'Call Status',
               'Remarks', 'Action Type', 'Visit Action Status', 'Call ID']
    write_header(ws1, row, headers, bg=COLORS['red'])
    row = 3

    for _, r in ni_patients.iterrows():
        remarks = str(r.get('remarks', '') or '')
        vals = [
            r['patient_id'],
            r['agent_first_name'],
            r['call_date'],
            r['call_status'],
            remarks,
            r.get('action_type', ''),
            r.get('visit_action_status', ''),
            r['call_history_id'],
        ]
        write_row(ws1, row, vals)
        row += 1

    # Summary at bottom
    row += 1
    ws1.merge_cells(f'A{row}:H{row}')
    ws1[f'A{row}'] = 'Not Interested — Summary by Counsellor'
    sc(ws1[f'A{row}'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    row += 1

    write_header(ws1, row, ['Counsellor', 'Not Interested Count', '% of Total NI', '', '', '', '', ''])
    row += 1

    ni_by_agent = ni_patients.groupby('agent_first_name')['patient_id'].nunique().sort_values(ascending=False)
    total_ni = ni_by_agent.sum()
    for agent, count in ni_by_agent.items():
        pct = f"{_pct(count, total_ni)}%"
        write_row(ws1, row, [agent, count, pct, '', '', '', '', ''], bg=COLORS['peach'])
        row += 1
    write_row(ws1, row, ['TOTAL', total_ni, '100%', '', '', '', '', ''], bg=COLORS['gray'], bold=True)

    auto_width(ws1, 8)

    # ==================================================================
    # SHEET 2: User Stats — pivot per counsellor
    # ==================================================================
    ws2 = wb.create_sheet("User Stats")

    row = 1
    ws2.merge_cells('A1:J1')
    ws2['A1'] = f"Counsellor Wise Performance Stats"
    sc(ws2['A1'], bg=COLORS['dark_blue'], fc=COLORS['white'], bold=True)
    ws2.row_dimensions[1].height = 30
    row = 2

    stat_headers = [
        'Counsellor',
        'Unique\nOutreach',
        'Connected',
        'Connected %',
        'Not Connected',
        'Visited',
        'Booking',
        'Follow Up',
        'Not Interested',
        'Care Impact\nRate',
    ]
    write_header(ws2, row, stat_headers)
    row = 3

    # Calculate per agent from call_df (deduped per call)
    # For patient-level metrics, use patient_df (deduped per patient)
    agents = sorted(call_df['agent_first_name'].unique())

    grand = {
        'outreach': 0, 'connected': 0, 'not_connected': 0,
        'visited': 0, 'booking': 0, 'follow_up': 0, 'not_interested': 0,
    }

    for agent in agents:
        agent_calls = call_df[call_df['agent_first_name'] == agent]
        agent_patients = patient_df[patient_df['agent_first_name'] == agent]

        outreach = int(agent_patients['patient_id'].nunique())
        connected = int(agent_patients[agent_patients['call_status'].isin(['connected', 'connect', 'connectec'])]['patient_id'].nunique())
        not_connected = max(0, outreach - connected)
        visited = int(agent_patients[agent_patients['call_reason'] == 'visited']['patient_id'].nunique())
        booking = int(agent_patients[agent_patients['call_reason'] == 'booking']['patient_id'].nunique())
        follow_up = int(agent_patients[agent_patients['call_reason'] == 'follow_up']['patient_id'].nunique())
        not_interested = int(agent_patients[agent_patients['call_reason'] == 'not_interested']['patient_id'].nunique())
        conn_pct = f"{_pct(connected, outreach)}%"
        care_impact = f"{_pct(visited + booking, connected)}%"

        vals = [agent, outreach, connected, conn_pct, not_connected,
                visited, booking, follow_up, not_interested, care_impact]

        # Color code rows
        bg = None
        for ci, v in enumerate(vals, 1):
            cell = ws2.cell(row=row, column=ci, value=v)
            if ci == 1:
                sc(cell, bg=COLORS['light_blue_2'], fc=COLORS['black'], bold=True, ah='left')
            elif ci == 6:  # visited
                sc(cell, bg=COLORS['light_green'], bold=True)
            elif ci == 7:  # booking
                sc(cell, bg=COLORS['light_green'], bold=True)
            elif ci == 9:  # not_interested
                sc(cell, bg=COLORS['peach'], bold=True)
            elif ci == 10:  # care impact
                sc(cell, bg=COLORS['green'], fc=COLORS['white'], bold=True)
            else:
                sc(cell)

        grand['outreach'] += outreach
        grand['connected'] += connected
        grand['not_connected'] += not_connected
        grand['visited'] += visited
        grand['booking'] += booking
        grand['follow_up'] += follow_up
        grand['not_interested'] += not_interested

        row += 1

    # TOTAL row
    total_conn_pct = f"{_pct(grand['connected'], grand['outreach'])}%"
    total_care = f"{_pct(grand['visited'] + grand['booking'], grand['connected'])}%"
    total_vals = ['TOTAL', grand['outreach'], grand['connected'], total_conn_pct,
                  grand['not_connected'], grand['visited'], grand['booking'],
                  grand['follow_up'], grand['not_interested'], total_care]

    for ci, v in enumerate(total_vals, 1):
        cell = ws2.cell(row=row, column=ci, value=v)
        sc(cell, bg=COLORS['gray'], fc=COLORS['black'], bold=True, ah='left' if ci == 1 else 'center')

    auto_width(ws2, 10)

    # Save
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"reports/Continental_Analysis_Report_{timestamp}.xlsx"
    import os
    os.makedirs("reports", exist_ok=True)
    wb.save(filename)
    print(f"\nReport saved: {filename}")
    print(f"Sheets: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()
