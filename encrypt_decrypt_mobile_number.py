import base64
from Crypto.Cipher import AES
from Crypto.Protocol.KDF import PBKDF2
from Crypto.Util.Padding import pad, unpad

def encrypt_data(data, fernet_key):
    aes_key = PBKDF2(fernet_key, salt=b'', dkLen=32)
    cipher = AES.new(aes_key, AES.MODE_ECB)
    padded_plaintext = pad(data.encode(), AES.block_size)
    ciphertext = cipher.encrypt(padded_plaintext)
    return base64.b64encode(ciphertext).decode()

def decrypt_data(encrypted_data, fernet_key):
    aes_key = PBKDF2(fernet_key, salt=b'', dkLen=32)
    cipher = AES.new(aes_key, AES.MODE_ECB)
    decoded_ciphertext = base64.b64decode(encrypted_data.encode())
    decrypted_data = cipher.decrypt(decoded_ciphertext)
    unpadded_data = unpad(decrypted_data, AES.block_size)
    return unpadded_data.decode()

if __name__ == "__main__":
    fernet_key = 'J5t-DSYZuyd3Q9KLg2ZHx_kbS3nYS7LkyV2FU0ekwuk='
    input_data = input("Enter mobile number or encrypted text: ").strip()

    try:
        if input_data.isdigit() and len(input_data) >= 10:
            encrypted = encrypt_data(input_data, fernet_key)
            print(f"\n🔒 Encrypted Mobile Number: {encrypted}")
        else:
            decrypted = decrypt_data(input_data, fernet_key)
            print(f"\n🔓 Decrypted Mobile Number: {decrypted}")
    except Exception as e:
        print(f"\n⚠️ Error: {str(e)}")
