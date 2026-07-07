"""Debug: test the new get_pending_opportunities logic."""
import pymongo
from datetime import datetime
import sys
sys.path.insert(0, r'c:\Users\Aryan\OneDrive\Desktop\wp-web-Automated-analytics')
from clearmedi_script import get_pending_opportunities

URI = "mongodb+srv://rishav-2:rishav123@cluster0.7pi1njv.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0"
client = pymongo.MongoClient(URI, tlsAllowInvalidCertificates=True)
db = client['clear_medi_prod']

end_date = datetime(2026, 6, 26)
print(f"end_date = {end_date}")
result = get_pending_opportunities(db, end_date=end_date)
print("\nResult:")
for journey, centers in result.items():
    print(f"  {journey}: {centers}")

client.close()
