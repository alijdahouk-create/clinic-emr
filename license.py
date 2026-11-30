"""Al Borg activation: only the owner of the signing key can switch Al Borg on for a clinic.

An activation code = the clinic's name + date, signed with the owner's private Ed25519 key. Clinic EMR checks it with
PUBLIC_KEY below; a code only works for the clinic name it was made for. The private key is created once on the
owner's PC (%USERPROFILE%\\ClinicEMRData\\alborg_signing_key.pem) and must never be copied into the project or GitHub.

Owner: make_alborg_code.bat (owner's PC only - not part of the program others get) prints a code for a clinic.
"""
import base64, json, os, sys, time

PUBLIC_KEY = "CWLZrW0Fq2+WteKlUAR5YgeVT8uvYFHOEzKZVFmP7ZE="  # filled in once from the owner's key (see make_key) - the matching private key stays on the owner's PC
KEY_FILE = os.path.join(os.environ.get("CLINIC_EMR_DATA") or os.path.join(os.path.expanduser("~"), "ClinicEMRData"),
                        "alborg_signing_key.pem")


def _norm(name):
    return " ".join(str(name or "").lower().split())


def verify(code, clinic_name):
    """True when the code was signed by the owner for this clinic's name."""
    if not code or not PUBLIC_KEY:
        return False
    try:
        from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
        body_b64, sig_b64 = code.strip().split(".")
        body = base64.urlsafe_b64decode(body_b64 + "=" * (-len(body_b64) % 4))
        sig = base64.urlsafe_b64decode(sig_b64 + "=" * (-len(sig_b64) % 4))
        Ed25519PublicKey.from_public_bytes(base64.b64decode(PUBLIC_KEY)).verify(sig, body)
        data = json.loads(body)
        return data.get("feature") == "alborg" and _norm(data.get("clinic")) == _norm(clinic_name)
    except Exception:
        return False


def allowed(settings):
    return verify(settings.get("alborg_code"), settings.get("clinic_name"))


# ---- the Al Borg add-on: shipped encrypted inside the signed package (alborg_addon.bin); the key travels only
# inside the owner's activation codes, so the add-on cannot be opened or read on a PC that was not activated.
ADDON_KEY_FILE = os.path.join(os.path.dirname(KEY_FILE), "alborg_addon_key.txt")  # owner's PC only


def addon_key(create=False):
    """Owner: the add-on key (made once on the owner's PC, never uploaded)."""
    if not os.path.isfile(ADDON_KEY_FILE):
        if not create:
            return None
        from cryptography.fernet import Fernet
        with open(ADDON_KEY_FILE, "x", encoding="ascii") as f:
            f.write(Fernet.generate_key().decode())
    with open(ADDON_KEY_FILE, encoding="ascii") as f:
        return f.read().strip().encode()


def code_key(code):
    """The add-on key carried by an activation code ('' for older codes)."""
    try:
        body_b64 = code.strip().split(".")[0]
        return json.loads(base64.urlsafe_b64decode(body_b64 + "=" * (-len(body_b64) % 4))).get("k") or ""
    except Exception:
        return ""


def unlock_addon(app_dir, out_dir, key):
    """Activated PC: decrypt the add-on from the package into out_dir with the Al Borg key (from an activation code
    or delivered by the author's Control panel). Returns out_dir, or '' when it cannot."""
    import io, zipfile
    blob = os.path.join(app_dir, "alborg_addon.bin")
    k = key
    if not (k and os.path.isfile(blob)):
        return ""
    try:
        from cryptography.fernet import Fernet
        with open(blob, "rb") as f:
            data = Fernet(k.encode()).decrypt(f.read())
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for n in z.namelist():
                p = os.path.join(out_dir, *n.split("/"))
                os.makedirs(os.path.dirname(p), exist_ok=True)
                with open(p, "wb") as f:
                    f.write(z.read(n))
        return out_dir
    except Exception:
        return ""
