"""Seal a small secret to one PC's public key, so only that PC's private key can open it - even over a public file.

Used to deliver the Al Borg unlock key from the author's Control panel to a single activated PC: the panel seals it
to that PC's public key (from its check-in); the PC opens it with the private key kept only in its data folder.
X25519 key agreement with an ephemeral key, HKDF-SHA256, AES-256-GCM.
"""
import base64, os

INFO = b"clinic-emr-alborg"


def seal(pub_b64, data):
    """Seal bytes `data` to the public key `pub_b64`; returns a base64 string anyone may carry but only the holder
    of the matching private key can open."""
    from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey, X25519PublicKey
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.hkdf import HKDF
    from cryptography.hazmat.primitives import hashes, serialization
    pub = X25519PublicKey.from_public_bytes(base64.b64decode(pub_b64))
    eph = X25519PrivateKey.generate()
    shared = eph.exchange(pub)
    key = HKDF(algorithm=hashes.SHA256(), length=32, salt=None, info=INFO).derive(shared)
    nonce = os.urandom(12)
    ct = AESGCM(key).encrypt(nonce, data if isinstance(data, bytes) else data.encode(), None)
    eph_pub = eph.public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)
    return base64.b64encode(eph_pub + nonce + ct).decode()


def unseal(priv, blob_b64):
    """Open a sealed blob with this PC's private key object; returns the original bytes (raises on tampering)."""
    from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PublicKey
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.hkdf import HKDF
    from cryptography.hazmat.primitives import hashes
    raw = base64.b64decode(blob_b64)
    eph_pub = X25519PublicKey.from_public_bytes(raw[:32])
    nonce, ct = raw[32:44], raw[44:]
    shared = priv.exchange(eph_pub)
    key = HKDF(algorithm=hashes.SHA256(), length=32, salt=None, info=INFO).derive(shared)
    return AESGCM(key).decrypt(nonce, ct, None)
