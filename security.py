import base64
import hashlib
import os
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

from database import DB_PATH


def encryption_key():
    secret = os.getenv("INVENTORY_AES_KEY", "change-this-key-before-production")
    return hashlib.sha256(secret.encode("utf-8")).digest()


def encrypt_payload(kind, object_id):
    nonce = os.urandom(12)
    plaintext = f"{kind}:{object_id}".encode("utf-8")
    ciphertext = AESGCM(encryption_key()).encrypt(nonce, plaintext, None)
    encoded = base64.urlsafe_b64encode(nonce + ciphertext).decode("ascii").rstrip("=")
    return f"inventoryapp://open/{encoded}"


def decrypt_payload(payload):
    prefix = "inventoryapp://open/"
    if not payload.startswith(prefix):
        raise ValueError("Неверный формат QR-кода")
    encoded = payload[len(prefix):]
    raw = base64.urlsafe_b64decode(encoded + "=" * (-len(encoded) % 4))
    nonce, ciphertext = raw[:12], raw[12:]
    plaintext = AESGCM(encryption_key()).decrypt(nonce, ciphertext, None).decode("utf-8")
    kind, object_id = plaintext.split(":", 1)
    if kind not in ("asset", "room"):
        raise ValueError("Неизвестный тип объекта")
    return kind, object_id
