"""
Query clearmedi DB: count total NEW opportunities center-wise for camp journey.
'New' = patients with status == 'New' (never contacted / freshly created).
"""
import pymongo
from collections import defaultdict

MONGO_URI = "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0"

client = pymongo.MongoClient(MONGO_URI, tlsAllowInvalidCertificates=True)
db = client['clear_medi_prod']

print("=" * 55)
print("  NEW OPPORTUNITIES — CAMP (center-wise)")
print("=" * 55)

# Query patients with status='New' for camp journey
camp_counts = defaultdict(int)
total_camp = 0
for p in db['patients'].find({'journey': 'camp', 'status': 'New'}, {'center': 1}):
    center = p.get('center', 'Unknown') or 'Unknown'
    camp_counts[center] += 1
    total_camp += 1

print(f"\nJourney: CAMP")
print(f"{'Center':<30} {'New Opportunities':>18}")
print("-" * 50)
for center, count in sorted(camp_counts.items(), key=lambda x: -x[1]):
    print(f"{center:<30} {count:>18,}")
print("-" * 50)
print(f"{'TOTAL':<30} {total_camp:>18,}")

print("\n")
print("=" * 55)
print("  NEW OPPORTUNITIES — IP/POST-DISCHARGE (center-wise)")
print("=" * 55)

ip_counts = defaultdict(int)
total_ip = 0
for p in db['patients'].find({'journey': 'ip', 'status': 'New'}, {'center': 1}):
    center = p.get('center', 'Unknown') or 'Unknown'
    ip_counts[center] += 1
    total_ip += 1

print(f"\nJourney: IP / Post-Discharge")
print(f"{'Center':<30} {'New Opportunities':>18}")
print("-" * 50)
for center, count in sorted(ip_counts.items(), key=lambda x: -x[1]):
    print(f"{center:<30} {count:>18,}")
print("-" * 50)
print(f"{'TOTAL':<30} {total_ip:>18,}")

print(f"\n{'GRAND TOTAL (Camp + IP)':<30} {total_camp + total_ip:>18,}")

client.close()
