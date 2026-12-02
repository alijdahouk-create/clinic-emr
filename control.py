"""The author's on/off switch for installed copies of Clinic EMR.

Every hour (and when the service starts) an installed copy reads control/control.json from GitHub. That notice is
signed with the author's key (the same key as the releases); a notice without the author's signature, or not newer
than the last one seen, is ignored. The notice switches copies off by their install ID (emr_core.install_id) -
every copy (all_off) or named ones (off: [ids]). The typed clinic name is never used here, so spelling never matters.

A copy that is switched off stops reading the shared folder, WeCare and Al Borg and shows only "EMR is not active on
this PC". A later signed notice switches it on again. Nothing is deleted: the data and settings stay on the PC.
The last notice is kept on the PC, so the state holds without internet. A developer copy (no RELEASE.json) is never
switched off. Updates keep running while a copy is off.
"""
import base64, json, os, threading, time

import emr_core as E

HERE = os.path.dirname(os.path.abspath(__file__))
URL = "https://github.com/alijdahouk-create/clinic-emr/raw/main/control/"
STATE_FILE = os.path.join(E.DATA_DIR, "control_state.json")
OFF_MESSAGE = "EMR is not active on this PC."
EVERY_MIN = 60
state = {"checked": None, "result": ""}


def verify(body, sig):
    """The notice as a dict if the author signed it, else None."""
    try:
        import license
        from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
        Ed25519PublicKey.from_public_bytes(base64.b64decode(license.PUBLIC_KEY)).verify(base64.b64decode(sig.strip()), body)
        d = json.loads(body)
        return d if d.get("product") == "Clinic EMR" and d.get("issued") else None
    except Exception:
        return None


def _saved():
    try:
        with open(STATE_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def installed():
    return os.path.isfile(os.path.join(HERE, "RELEASE.json"))


def blocked():
    """The message to show when this copy is switched off, else '' (on)."""
    if not installed():
        return ""
    n = _saved().get("notice") or {}
    mine = E.install_id()
    off = bool(n.get("all_off")) or mine in set(n.get("off") or [])
    if off and mine in set(n.get("on") or []):  # an explicit 'on' for this PC overrides all_off
        off = False
    return (n.get("message") or OFF_MESSAGE) if off else ""


def alborg_key():
    """The Al Borg unlock key the author's Control panel sealed to THIS PC (else ''). Only this PC can open it."""
    if not installed():
        return ""
    blob = ((_saved().get("notice") or {}).get("alborg") or {}).get(E.install_id())
    if not blob:
        return ""
    try:
        import sealbox
        return sealbox.unseal(E.install_private(), blob).decode()
    except Exception:
        return ""


def analytics_on():
    """True when the author switched the clinic-wide HDF / BP analytics tabs on for THIS PC."""
    if not installed():
        return False
    n = _saved().get("notice") or {}
    return bool(n.get("analytics_all")) or E.install_id() in set(n.get("analytics") or [])


def kpi_on():
    """True when the author switched the clinic KPI tab on for THIS PC (separate from the HDF / BP switch)."""
    if not installed():
        return False
    n = _saved().get("notice") or {}
    return E.install_id() in set(n.get("kpi") or [])


def check():
    """Read the latest notice. Returns True when this copy's on/off state changed."""
    state["checked"] = time.time()
    if not installed():
        state["result"] = "developer copy - never switched off"
        return False
    import shutil, tempfile, updater
    d = tempfile.mkdtemp(prefix="cemr-ctl-")
    try:
        try:
            updater._download(URL + "control.json", os.path.join(d, "c.json"), zip_only=False)
            updater._download(URL + "control.sig", os.path.join(d, "c.sig"), zip_only=False)
        except Exception as e:
            state["result"] = f"could not read the notice ({e})"[:200]
            return False
        body = open(os.path.join(d, "c.json"), "rb").read()
        notice = verify(body, open(os.path.join(d, "c.sig"), "rb").read().decode("ascii", "replace"))
    finally:
        shutil.rmtree(d, ignore_errors=True)
    if not notice:
        state["result"] = "ignored a notice not signed by the author"
        return False
    if (notice.get("issued") or "") <= ((_saved().get("notice") or {}).get("issued") or ""):
        state["result"] = "no new notice"
        return False
    before, before_ab, before_an = blocked(), alborg_key(), (analytics_on(), kpi_on())
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump({"notice": notice, "saved": time.strftime("%Y-%m-%d %H:%M")}, f, indent=1)
    after, after_ab, after_an = blocked(), alborg_key(), (analytics_on(), kpi_on())
    if before_ab and not after_ab:  # Al Borg switched off: remove the unlocked add-on from this PC
        import shutil
        shutil.rmtree(os.path.join(E.DATA_DIR, "alborg_addon"), ignore_errors=True)
    changed = bool(before) != bool(after) or bool(before_ab) != bool(after_ab) or before_an != after_an
    state["result"] = ("switched OFF by the author" if after else
                       ("Al Borg switched " + ("on" if after_ab else "off") if bool(before_ab) != bool(after_ab) else "on"))
    print(time.strftime("%Y-%m-%d %H:%M:%S"), "control:", state["result"], flush=True)
    return changed


def loop(restart):
    """Hourly; restarts the service when this copy is switched off or on."""
    while True:
        time.sleep(EVERY_MIN * 60)
        try:
            if check():
                restart()
                return
        except Exception as e:
            state["result"] = f"check failed: {type(e).__name__}"
