import os
import time
import excel2img
import base64
import requests
from twilio.rest import Client

# Load Twilio credentials from environment variables, never from source code..
TWILIO_ACCOUNT_SID = os.getenv("TWILIO_ACCOUNT_SID", "")
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN", "")

TWILIO_SANDBOX_NUMBER = 'whatsapp:+14155238886' 

# We will use uguu.se which doesn't need an API key and provides reliable direct image links

def upload_image_to_temporary_host(image_path):
    """Uploads a local image to uguu.se and returns the public URL."""
    print("Uploading image to temporary hosting (uguu.se) so Twilio can read it...")
    with open(image_path, "rb") as file:
        url = "https://uguu.se/upload"
        
        files = {"files[]": file}
        res = requests.post(url, files=files)
        
        if res.status_code == 200:
            try:
                data = res.json()
                public_url = data["files"][0]["url"]
                print(f"✅ Image securely uploaded. Public URL: {public_url}")
                return public_url
            except Exception as e:
                print(f"❌ Failed to parse upload response: {e}")
                return None
        else:
            print(f"❌ Failed to upload image. Status: {res.status_code}, Response: {res.text}")
            return None

def extract_and_send_whatsapp_background():
    print("Starting SILENT Background WhatsApp Test via Twilio...")
    if not TWILIO_ACCOUNT_SID or not TWILIO_AUTH_TOKEN:
        print("Error: Set TWILIO_ACCOUNT_SID and TWILIO_AUTH_TOKEN in environment variables.")
        return
    
    excel_file = "Daily_Analytics_Report_12-03-2026_to_12-03-2026.xlsx" 
    
    if not os.path.exists(excel_file):
        print(f"Error: Could not find '{excel_file}'.")
        return

    img_filename = "patient_engagement_test.png"
    
    # --- STEP 1: EXTRACT IMAGE ---
    print(f"Extracting 'Patient Engagement' sheet from '{excel_file}'...")
    try:
        excel2img.export_img(excel_file, img_filename, "Patient Engagement", None)
        print(f"✅ Success! Image saved locally as {img_filename}")
    except Exception as e:
        print(f"❌ Failed to extract image: {e}")
        return

    # --- STEP 2: GET PHONE NUMBER ---
    print("\n--- Sending Image ---")
    print("MANDATORY: You must have sent 'join science-fiction' to +1 415 523 8886 from your WhatsApp before testing this!")
    target_number = input('Enter the phone number you want to receive the message on (e.g., +919876543210): ').strip()
    
    if not target_number.startswith('+'):
        print("❌ Error: Phone number must start with '+' and country code (e.g., +91)")
        return
        
    # --- STEP 3: UPLOAD IMAGE FOR TWILIO ---
    public_image_url = upload_image_to_temporary_host(img_filename)
    if not public_image_url:
        return
        
    # --- STEP 4: SEND VIA TWILIO API ---
    print(f"Sending invisible background message to {target_number} via Twilio API...")
    
    try:
        client = Client(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN)
        
        # Twilio requires phone numbers to have 'whatsapp:' prefix
        to_whatsapp_number = f'whatsapp:{target_number}'
        
        # Extract the date from the filename, or use today's date
        date_str = excel_file.split('_to_')[-1].replace('.xlsx', '')
        caption = f"Patient Engagement Performance:{date_str}"
        
        # Send the message
        message = client.messages.create(
            body=caption,
            from_=TWILIO_SANDBOX_NUMBER,
            media_url=[public_image_url],
            to=to_whatsapp_number
        )
        
        print(f"✅ API Message queued successfully! SID: {message.sid}")
        print("You should receive the WhatsApp message from the Twilio number within 5-10 seconds.")
        
    except Exception as e:
        print(f"❌ Failed to send Twilio message: {e}")
        print("Did you remember to send 'join science-fiction' to the Sandbox number from your phone first?")
        
    finally:
        # Cleanup the local image file after sending
        if os.path.exists(img_filename):
            os.remove(img_filename)
            print("Cleaned up local temporary image file.")

if __name__ == "__main__":
    extract_and_send_whatsapp_background()
