"""Clinic EMR as a desktop program: its own window and taskbar icon (Windows' built-in WebView2 engine),
no Edge window, no access key in an address bar.

Built into 'Clinic EMR.exe' by build_exe.bat. The exe sits in this folder and starts the background
scanner (clinic_emr.py --service, with the installed Python) when it isn't running yet.
"""
import ctypes, json, os, subprocess, sys, threading, time, urllib.request

FROZEN = getattr(sys, "frozen", False)
HERE = os.path.dirname(sys.executable if FROZEN else os.path.abspath(__file__))
# NOT under AppData: Windows redirects AppData writes of programs started from packaged apps (e.g. the Claude
# desktop app) into a hidden private copy, so the service and the window ended up with two different key files
# ('Window is out of date' after every update). The user's home folder is never redirected: one folder for all.
try:  # a second clinic on the same PC: its own data folder and port (instance.json, written by the installer)
    with open(os.path.join(HERE, "instance.json"), encoding="utf-8") as _f:
        INSTANCE = json.load(_f)
except (OSError, ValueError):
    INSTANCE = {}
DATA_DIR = (os.environ.get("CLINIC_EMR_DATA") or INSTANCE.get("data_dir")
            or os.path.join(os.path.expanduser("~"), "ClinicEMRData"))
SERVER_INFO = os.path.join(DATA_DIR, "server.json")
ICON = next((p for p in (os.path.join(HERE, "logo.ico"), os.path.join(os.path.dirname(HERE), "dialysis-emr", "logo.ico"))
             if os.path.exists(p)), "")


def running():
    try:
        with open(SERVER_INFO, encoding="utf-8") as f:
            info = json.load(f)
        with urllib.request.urlopen(f"http://127.0.0.1:{info['port']}/api/hello", timeout=2) as r:
            if json.load(r).get("app") == "clinic-emr":
                return info
    except Exception:
        pass
    return None


def pythonw():
    for c in (os.path.expandvars(r"%LocalAppData%\Programs\Python\Python312\pythonw.exe"),
              os.path.join(os.path.dirname(sys.executable), "pythonw.exe") if not FROZEN else ""):
        if c and os.path.exists(c):
            return c
    return "pythonw"


def message(text):
    ctypes.windll.user32.MessageBoxW(0, text, "Clinic EMR", 0x10)


def ensure_service(wait=60):
    """The running service's info; starts the background scanner + server first when it is not running."""
    info = running()
    if not info:
        subprocess.Popen([pythonw(), os.path.join(HERE, "clinic_emr.py"), "--service"], cwd=HERE,
                         creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP, close_fds=True)
        for _ in range(wait):
            time.sleep(0.5)
            info = running()
            if info:
                break
    return info


class Api:
    """Called by the page (window.pywebview.api): whenever the service refuses the page's key or cannot be
    reached, the page asks for the current key here - read fresh from server.json, starting the service if it
    is down - and carries on. The window never needs closing and reopening."""

    _lock = threading.Lock()  # several requests can fail at once: only one of them starts the service

    def token(self):
        with self._lock:
            info = ensure_service(wait=40)
        return info["token"] if info else ""


def main():
    info = ensure_service()
    if not info:
        return message("Clinic EMR could not start its background service.\n"
                       f"See {os.path.join(DATA_DIR, 'service.log')}")
    try:
        import webview
    except ImportError:
        return message("The window component is missing. In Clinic Hub run SETUP → Install / update packages.")
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("DaVita.ClinicEMR" + (f".{INSTANCE.get('port')}" if INSTANCE else ""))  # own taskbar button
    # the key goes in '?t=' (WebView2 drops '#…'); the page removes it from the address straight away
    webview.create_window("Clinic EMR" + (f" - {INSTANCE['name']}" if INSTANCE.get("name") else ""), f"http://127.0.0.1:{info['port']}/?t={info['token']}",
                          width=1500, height=950, min_size=(900, 600), confirm_close=False, js_api=Api())
    # The window carries the key on EVERY request in its user agent ('ClinicEMR-Window/<key>'), so the service knows it
    # no matter what the page has stored: an old key kept in the window's storage or cookie (which caused 'Window is
    # out of date' after updates) can no longer lock it out. The key is the service's permanent one (token.txt).
    ua = f"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) ClinicEMR-Window/{info['token']}"
    # storage_path keeps the window's settings between runs (not private mode)
    webview.start(gui="edgechromium", private_mode=False, storage_path=os.path.join(DATA_DIR, "window"),
                  icon=ICON if os.path.exists(ICON) else None, user_agent=ua)


if __name__ == "__main__":
    main()
