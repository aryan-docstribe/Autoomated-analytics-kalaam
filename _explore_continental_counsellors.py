"""Check counsellor names for the two requested agents in continental data."""
import sys
from datetime import datetime
from continental import fetch_continental_data, calculate_metrics_for_calls, calculate_pending_count

start = datetime.strptime(sys.argv[1], "%d-%m-%Y").date()
end = datetime.strptime(sys.argv[2], "%d-%m-%Y").date()
center = sys.argv[3] if len(sys.argv) > 3 else None

df, pending_df, ni_df, raw_df = fetch_continental_data(start, end, center)

TARGETS = ['NAGAM SIVA NAGA PRASAD', 'PYARAKA SRI HARI']

print("=== Distinct counsellor_name values in calls ===")
names = sorted(df['counsellor_name'].dropna().str.strip().unique())
for n in names:
    mark = ' <== MATCH' if n.upper() in [t.upper() for t in TARGETS] else ''
    print(f"  '{n}'{mark}")

print("\n=== Distinct counsellor_name in pending_df ===")
pnames = sorted(pending_df['counsellor_name'].dropna().str.strip().unique()) if not pending_df.empty else []
for n in pnames:
    mark = ' <== MATCH' if n.upper() in [t.upper() for t in TARGETS] else ''
    print(f"  '{n}'{mark}")

print("\n=== Metrics for each target (calls dedup) ===")
calls = df.drop_duplicates(subset=['call_history_id']).copy()
calls['counsellor_name'] = calls['counsellor_name'].fillna('Unknown').str.strip()
for t in TARGETS:
    sub = calls[calls['counsellor_name'].str.upper() == t.upper()]
    if sub.empty:
        print(f"  {t}: NO CALLS")
        m = {'outreach':0,'connected':0,'connected_pct':0,'completed':0,'bookings':0,'follow_up':0,'not_interested':0}
    else:
        m = calculate_metrics_for_calls(sub)
    # pending for this counsellor
    if not pending_df.empty:
        psub = pending_df[pending_df['counsellor_name'].fillna('').str.strip().str.upper() == t.upper()]
        pend = calculate_pending_count(psub, end)
    else:
        pend = 0
    print(f"  {t}: outreach={m['outreach']} connected={m['connected']} completed={m['completed']} "
          f"bookings={m['bookings']} follow_up={m['follow_up']} not_interested={m['not_interested']} pending={pend}")
