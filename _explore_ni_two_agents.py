"""Verify engagement + pending for the two target agents in NI_continental."""
import sys
from datetime import datetime
import NI_continental as ni

start = datetime.strptime(sys.argv[1], "%d-%m-%Y").date()
end = datetime.strptime(sys.argv[2], "%d-%m-%Y").date()

TARGETS = [
    ('NAGAM SIVA NAGA PRASAD', 'shiva.n@kalaam.com'),
    ('PYARAKA SRI HARI',       'sri.hari@kalaam.com'),
]
target_emails = {e.lower() for _, e in TARGETS}

print("Fetching agent engagement...")
ipd_df = ni.fetch_agent_engagement(start, end)

print("Fetching PA pending opportunities...")
combined_rows, _unassigned = ni.fetch_pa_pending_opportunities(end)

# pending per email = sum(new+fu)
pend_by_email = {}
for _name, _email, _dept, _new, _fu in combined_rows:
    em = (_email or '').strip().lower()
    if em in target_emails:
        pend_by_email[em] = pend_by_email.get(em, 0) + _new + _fu
        print(f"  pending row: {_name} <{em}> dept={_dept} new={_new} fu={_fu}")

print("\n=== Per-agent result ===")
for name, email in TARGETS:
    em = email.lower()
    if not ipd_df.empty:
        sub = ipd_df[ipd_df['agent_email'].str.strip().str.lower() == em]
    else:
        sub = ipd_df
    m = ni._compute_metrics(sub if not sub.empty else ipd_df.iloc[0:0])
    pend = pend_by_email.get(em, 0)
    print(f"\n{name} <{email}>")
    print(f"  outreach={m['outreach']} connected={m['connected']} ({m['connected_pct']}%) "
          f"not_connected={m['not_connected']} visited={m['visited']} booking={m['booking']} "
          f"follow_up={m['follow_up']} not_interested={m['not_interested']} "
          f"care_impact={m['care_impact_rate']}% PENDING={pend}")

total_pend = sum(pend_by_email.get(e.lower(), 0) for _, e in TARGETS)
print(f"\nTOTAL PENDING (both agents): {total_pend}")
