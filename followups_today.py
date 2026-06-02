import psycopg2
import pandas as pd
from datetime import datetime, timezone, timedelta

IST = timezone(timedelta(hours=5, minutes=30))

conn = psycopg2.connect(
    host="34.93.65.151",
    port=5432,
    dbname="yashoda-pilot",
    user="postgres",
    password=")IKS]x2fkTk7Uj6i",
)

today_ist = datetime.now(IST).date()
start_ts = f"{today_ist} 00:00:00+05:30"
end_ts = f"{today_ist} 23:59:59+05:30"

query = """
SELECT
    p.client_uhid           AS client_uhid,
    p.name                  AS patient_name,
    TRIM(CONCAT(COALESCE(u.first_name, ''), ' ', COALESCE(u.last_name, ''))) AS agent_name,
    ch.call_status          AS call_status,
    ch.call_reason          AS call_reason,
    ch.remarks              AS remarks,
    TO_CHAR(ch.follow_up_date AT TIME ZONE 'Asia/Kolkata', 'DD-MM-YYYY HH24:MI:SS') AS follow_up_date_ist,
    TO_CHAR(ch.created_at     AT TIME ZONE 'Asia/Kolkata', 'DD-MM-YYYY HH24:MI:SS') AS created_at_ist
FROM call_history ch
JOIN patients p ON p.id = ch.patient_id
LEFT JOIN users u ON u.id = ch.created_by_id
WHERE ch.follow_up_date IS NOT NULL
  AND ch.created_at >= %s
  AND ch.created_at <= %s
ORDER BY ch.created_at DESC;
"""

df = pd.read_sql(query, conn, params=(start_ts, end_ts))
conn.close()

print(f"Follow-ups marked today ({today_ist}): {len(df)} records\n")
pd.set_option("display.max_rows", None)
pd.set_option("display.max_colwidth", 80)
pd.set_option("display.width", 220)
print(df.to_string(index=False))

out = f"reports/Yashoda_FollowUps_Marked_{today_ist.strftime('%d-%m-%Y')}.xlsx"
df_out = df.copy()
for col in df_out.select_dtypes(include=["datetimetz"]).columns:
    df_out[col] = df_out[col].dt.tz_localize(None)
df_out.to_excel(out, index=False)
print(f"\nSaved → {out}")
