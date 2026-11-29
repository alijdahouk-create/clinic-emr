"""Automatic updates for installed copies of Clinic EMR.

Once a day the service downloads the latest ClinicEMR.zip from GitHub. It installs it only when it is
  - newer than the installed version (the author's release date), and
  - genuine: signed by the author and every file unchanged. The check uses the public key of the copy that is
    already INSTALLED, so a package signed with any other key is refused, even one that carries its own key.
Then it copies the new files over the program folder (settings, data, logins and instance.json are not in the
package and are never touched), installs any new Python packages, and restarts the service. An open window keeps
working: the service comes back on the same port with the same access key.

Only installed copies update (a program folder with RELEASE.json). A developer copy never updates itself.
Always on for installed copies - there is no setting to stop it. 'update_url' (default: the GitHub package).
"""
import json, os, shutil, subprocess, sys, threading, time, urllib.request, zipfile

import emr_core as E

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_URL = "https://github.com/alijdahouk-create/clinic-emr/raw/main/ClinicEMR.zip"
FIRST_CHECK_MIN, EVERY_HOURS = 2, 6
WORK = os.path.join(E.DATA_DIR, "update")
state = {"checked": None, "result": "", "installed": None}
_lock = threading.Lock()


def log(msg):
    print(time.strftime("%Y-%m-%d %H:%M:%S"), "update:", msg, flush=True)
    state["result"] = msg


def installed():
    """The installed release's {version, date}, or None for a developer copy (no automatic updates there)."""
    try:
        with open(os.path.join(HERE, "RELEASE.json"), encoding="utf-8") as f:
            m = json.load(f)
        return {"version": m.get("version"), "date": m.get("date") or ""}
    except (OSError, ValueError):
        return None


def _download(url, dest, zip_only=True):
    if not url.lower().startswith(("http://", "https://")):  # a package on a shared folder (or a local test copy)
        shutil.copyfile(url, dest)
        return
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "ClinicEMR-updater", "Cache-Control": "no-cache"})
        with urllib.request.urlopen(req, timeout=120) as r, open(dest, "wb") as f:
            shutil.copyfileobj(r, f)
        if not zip_only or zipfile.is_zipfile(dest):
            return
    except Exception:
        pass
    # the same way the installer downloads: Windows' own web client, through the PC's proxy with the user's sign-in
    # (clinic networks often need that - Python alone gets a proxy error there)
    ps = ("$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; "
          "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; "
          "[Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials; "
          "Invoke-WebRequest -UseBasicParsing -Uri $env:CEMR_URL -OutFile $env:CEMR_DEST")
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], capture_output=True, text=True,
                       timeout=300, env=dict(os.environ, CEMR_URL=url, CEMR_DEST=dest),
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if r.returncode != 0 or (zip_only and not zipfile.is_zipfile(dest)):
        raise RuntimeError((r.stderr or r.stdout or "download failed").strip().splitlines()[0][:160] if (r.stderr or r.stdout) else "download failed")


def _python():
    exe = sys.executable
    return exe[:-len("pythonw.exe")] + "python.exe" if exe.lower().endswith("pythonw.exe") else exe


def check(restart):
    """Look for a newer genuine release and install it. restart() is called after a successful install.
    Returns a short message (also kept in state['result'] and the service log)."""
    if not _lock.acquire(blocking=False):
        return "an update check is already running"
    try:
        state["checked"] = time.time()
        cur = installed()
        if not cur:
            return log("developer copy - automatic updates are off")
        s = E.load_settings()
        url = s.get("update_url") or DEFAULT_URL
        shutil.rmtree(WORK, ignore_errors=True)
        os.makedirs(WORK, exist_ok=True)
        pkg = os.path.join(WORK, "ClinicEMR.zip")
        try:
            _download(url, pkg)
        except Exception as e:
            return log(f"could not download the latest version ({e}) - will try again later"[:300])
        stage = os.path.join(WORK, "new")
        try:
            with zipfile.ZipFile(pkg) as z:
                for n in z.namelist():  # never write outside the staging folder
                    if n.startswith(("/", "\\")) or ".." in n.replace("\\", "/").split("/"):
                        return log("refused: the package has unsafe file names")
                z.extractall(stage)
        except zipfile.BadZipFile:
            return log("refused: the download is not a Clinic EMR package")
        src = next((os.path.dirname(os.path.join(r, "clinic_emr.py")) for r, _, fs in os.walk(stage) if "clinic_emr.py" in fs), None)
        if not src:
            return log("refused: the download does not contain Clinic EMR")
        import release_check  # the INSTALLED checker and key
        res = release_check.check(src)
        if not res.get("ok"):
            return log(f"refused: not a genuine release ({res.get('problem') or 'changed files: ' + ', '.join(res.get('changed') or [])})")
        if (res.get("date") or "") <= (cur["date"] or ""):
            return log(f"up to date ({cur['version']})")
        old_req = _read(os.path.join(HERE, "requirements.txt"))
        new_req = _read(os.path.join(src, "requirements.txt"))
        if new_req and new_req != old_req:
            r = subprocess.run([_python(), "-m", "pip", "install", "--user", "--quiet", "--disable-pip-version-check",
                                "--no-warn-script-location", "-r", os.path.join(src, "requirements.txt")],
                               capture_output=True, text=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            if r.returncode != 0:
                return log("the new version needs packages that could not be installed - will try again later")
        for root, dirs, files in os.walk(src):
            dirs[:] = [d for d in dirs if d != "__pycache__"]
            rel = os.path.relpath(root, src)
            dst = HERE if rel == "." else os.path.join(HERE, rel)
            os.makedirs(dst, exist_ok=True)
            for fn in files:
                shutil.copyfile(os.path.join(root, fn), os.path.join(dst, fn))
        after = release_check.check(HERE)
        msg = f"updated {cur['version']} -> {res.get('version')}" + ("" if after.get("ok") else " (files check after copy failed)")
        log(msg)
        state["installed"] = res.get("version")
        shutil.rmtree(WORK, ignore_errors=True)
        restart()
        return msg
    finally:
        _lock.release()


def _read(p):
    try:
        with open(p, encoding="utf-8") as f:
            return f.read().replace("\r\n", "\n").strip()
    except OSError:
        return ""


def auto_loop(restart):
    """2 minutes after the service starts, then every 6 hours. Always on: there is no setting to turn it off."""
    time.sleep(FIRST_CHECK_MIN * 60)
    while True:
        try:
            check(restart)
        except Exception as e:
            log(f"check failed: {type(e).__name__}: {e}"[:300])
        time.sleep(EVERY_HOURS * 3600)
