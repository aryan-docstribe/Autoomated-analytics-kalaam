"""Per-center General/Private consulted totals for a given date."""
import os
import sys
from pathlib import Path
from datetime import datetime
import psycopg2
from dotenv import load_dotenv

load_dotenv(dotenv_path=Path(__file__).parent / ".env", override=True)

target_date = datetime.strptime(sys.argv[1] if len(sys.argv) > 1 else "2026-05-04",
                                "%Y-%m-%d").date()

conn = psycopg2.connect(
    host=os.environ.get("DB_HOST", "34.93.65.151"),
    port=int(os.environ.get("DB_PORT", 5432)),
    dbname="sushruta-pilot",
    user=os.environ.get("DB_USER", "postgres"),
    password=os.environ.get("DB_PASSWORD", ""),
)

QUERY = """
WITH group_names AS (
    SELECT
        ev.center_code,
        ev.group_pat_no,
        MIN(ev.source_group_code) AS primary_cons_code
    FROM external_visits ev
    WHERE ev.visit_date::date = %(target_date)s
      AND ev.center_code IN ('CL', 'SPH')
      AND ev.group_pat_no IS NOT NULL
      AND ev.opd_type != 'EMERGENCY'
    GROUP BY ev.center_code, ev.group_pat_no
),
deduped_group AS (
    SELECT DISTINCT ON (ev.center_code, ev.group_pat_no)
        ev.center_code,
        ev.opd_type,
        ev.prescription_json
    FROM external_visits ev
    JOIN group_names gn
      ON gn.center_code = ev.center_code
     AND gn.group_pat_no = ev.group_pat_no
    WHERE ev.visit_date::date = %(target_date)s
      AND ev.center_code IN ('CL', 'SPH')
      AND ev.opd_type != 'EMERGENCY'
    ORDER BY ev.center_code, ev.group_pat_no, ev.created_at
),
all_visits AS (
    SELECT ev.center_code, ev.opd_type, ev.prescription_json
    FROM external_visits ev
    WHERE ev.visit_date::date = %(target_date)s
      AND ev.center_code IN ('CL', 'SPH')
      AND ev.group_pat_no IS NULL
      AND ev.opd_type != 'EMERGENCY'

    UNION ALL

    SELECT center_code, opd_type, prescription_json
    FROM deduped_group
)
SELECT
    center_code,
    COUNT(*) FILTER (WHERE opd_type = 'GENERAL OPD' AND prescription_json IS NOT NULL) AS general_consulted,
    COUNT(*) FILTER (WHERE opd_type = 'PRIVATE OPD' AND prescription_json IS NOT NULL) AS private_consulted,
    COUNT(*) FILTER (WHERE prescription_json IS NOT NULL)                              AS total_consulted
FROM all_visits
GROUP BY center_code
ORDER BY center_code;
"""

cur = conn.cursor()
cur.execute(QUERY, {"target_date": target_date})

print(f"\nConsulted summary for {target_date.strftime('%d %b %Y')}\n")
print(f"  {'Center':<8} {'General Consulted':>18} {'Private Consulted':>18} {'Total Consulted':>18}")
print(f"  {'-'*8} {'-'*18:>18} {'-'*18:>18} {'-'*18:>18}")
for center, gen, priv, tot in cur.fetchall():
    print(f"  {center:<8} {gen:>18} {priv:>18} {tot:>18}")

conn.close()
