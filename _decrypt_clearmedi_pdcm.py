import pandas as pd
from encrypt_decrypt_mobile_number import decrypt_data

FERNET_KEY = 'J5t-DSYZuyd3Q9KLg2ZHx_kbS3nYS7LkyV2FU0ekwuk='

df = pd.read_excel('Clearmedi_pdcm.xlsx')

def safe_decrypt(val):
    try:
        return decrypt_data(str(val).strip(), FERNET_KEY)
    except Exception as e:
        return f"ERROR: {e}"

df['phone'] = df['phone_encrypted'].apply(safe_decrypt)

output_cols = ['name', 'phone', 'center', 'Visit Date', 'Doctor Name']
out_df = df[output_cols]

out_path = 'Clearmedi_pdcm_decrypted.xlsx'
out_df.to_excel(out_path, index=False)
print(f"Saved {len(out_df)} rows to {out_path}")
print(out_df.head(5).to_string())
