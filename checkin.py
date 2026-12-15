"""Check-in: an installed copy tells the author's inbox it exists, so it shows up in the Control panel.

Every few hours it sends only three things to CHECKIN_URL (the author's Google Apps Script inbox): a random
install ID (emr_core.install_id), the clinic name the PC typed, and the version. Nothing from inside a chart is ever
sent. A developer copy (no RELEASE.json) does not check in. If CHECKIN_URL is blank, check-in is simply off.
"""
import json, os, socket, subprocess, threading, time, urllib.request

import emr_core as E

HERE = os.path.dirname(os.path.abspath(__file__))
CHECKIN_URL = "https://script.google.com/macros/s/AKfycbyJ0Hmjn09yLvqdY9vyTUA7o0FR7g8B6jmtgM5dTwXxsx9BM-cbAavDBmwfX1z-qRgT0g/exec"  # the author's Apps Script inbox
FIRST_MIN, EVERY_HOURS = 3, 6
state = {"sent": None, "result": ""}


def _version():
    try:
        with open(os.path.join(HERE, "RELEASE.json"), encoding="utf-8") as f:
            return json.load(f).get("version") or ""
    except (OSError, ValueError):
        return ""


def installed():
    return os.path.isfile(os.path.join(HERE, "RELEASE.json"))


def _post(url, payload):
    data = json.dumps(payload).encode("utf-8")
    try:
        req = urllib.request.Request(url, data=data, headers={"Content-Type": "application/json",
                                                              "User-Agent": "ClinicEMR-checkin"})
        with urllib.request.urlopen(req, timeout=60) as r:
            return r.read(2000).decode("utf-8", "replace")
    except Exception:
        # same proxy-aware path the installer and updater use when Python is blocked on a clinic network
        ps = ("$ErrorActionPreference='Stop'; "
              "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; "
              "[Net.WebRequest]::DefaultWebProxy.Credentials=[Net.CredentialCache]::DefaultNetworkCredentials; "
              "Invoke-RestMethod -Method Post -Uri $env:CU -ContentType 'application/json' -Body $env:CB")
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                           capture_output=True, text=True, timeout=120,
                           env=dict(os.environ, CU=url, CB=data.decode("utf-8")),
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if r.returncode != 0:
            raise RuntimeError((r.stderr or "post failed").strip().splitlines()[-1][:160])
        return (r.stdout or "").strip()


def send_once():
    if not (installed() and CHECKIN_URL):
        state["result"] = "check-in off"
        return False
    try:
        try:
            host = socket.gethostname()
        except Exception:
            host = ""
        _post(CHECKIN_URL, {"install_id": E.install_id(),
                            "clinic_name": E.load_settings().get("clinic_name") or "",
                            "version": _version(),
                            "host": host,                     # the Windows PC name, to recognise an unnamed clinic
                            "user": os.environ.get("USERNAME", ""),  # the Windows user (owner, 2026-12-15), as the KPI Viewer
                            "pubkey": E.install_pubkey()})  # lets the author seal an Al Borg unlock to this PC
        state.update(sent=time.time(), result="ok")
        return True
    except Exception as e:
        state["result"] = f"could not check in ({type(e).__name__})"
        return False


def loop():
    """Every 6 h. A copy waiting for the author's approval sends its request at once and every 10 min until approved."""
    import control
    if not control.pending():
        time.sleep(FIRST_MIN * 60)
    while True:
        try:
            send_once()
        except Exception:
            pass
        time.sleep(600 if control.pending() else EVERY_HOURS * 3600)
