"""Clinic EMR Viewer - the view-only Clinic EMR for the other TMs, run from the TMs share.

Built into 'Clinic EMR Viewer.exe' (build_viewer.bat) with Python and everything inside, so a PC needs nothing
installed. It lives in '<TMs Shared Folder>\\^Clinic EMR Viewer' next to 'data\\', where the main PC publishes a
snapshot of its database whenever the data changed (publish.py). On opening it copies the newest snapshot to this PC
(%USERPROFILE%\\ClinicEMRViewer - the first time about 4.5 GB, then only when a newer one exists) and shows it
read-only: no scanning, no WeCare / Al Borg logins, no changes. Nothing is ever written to the share.
"""
import ctypes, json, os, shutil, sys, threading, time, urllib.request

FROZEN = getattr(sys, "frozen", False)
HERE = os.path.dirname(sys.executable if FROZEN else os.path.abspath(__file__))
SHARE_DATA = os.environ.get("CLINIC_EMR_SHARE_DATA") or os.path.join(HERE, "data")
LOCAL = os.path.join(os.path.expanduser("~"), "ClinicEMRViewer")  # not AppData (never redirected)
os.makedirs(LOCAL, exist_ok=True)
os.environ["CLINIC_EMR_DATA"] = LOCAL
os.environ["CLINIC_EMR_VIEWER"] = "1"


def message(text, icon=0x40):
    ctypes.windll.user32.MessageBoxW(0, text, "Clinic EMR Viewer", icon)


def _manifest(folder):
    try:
        with open(os.path.join(folder, "manifest.json"), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


def update_needed():
    share, local = _manifest(SHARE_DATA), _manifest(LOCAL)
    if not share:
        return None, local
    if not local or share.get("stamp", 0) > local.get("stamp", 0) or not os.path.isfile(os.path.join(LOCAL, "emr.db")):
        return share, local
    return None, local


def copy_snapshot(share_man):
    """Copy data\\emr.db from the share with a small progress window, then swap it in."""
    import tkinter as tk
    from tkinter import ttk
    src, part = os.path.join(SHARE_DATA, "emr.db"), os.path.join(LOCAL, "emr.db.part")
    total = os.path.getsize(src)
    root = tk.Tk()
    root.title("Clinic EMR Viewer")
    root.geometry("460x130")
    root.resizable(False, False)
    lab = tk.Label(root, text=f"Getting the latest Clinic EMR data (published {share_man.get('published', '')})…",
                   wraplength=430, justify="left")
    lab.pack(padx=14, pady=(14, 6), anchor="w")
    bar = ttk.Progressbar(root, length=430, maximum=total)
    bar.pack(padx=14)
    info = tk.Label(root, text="")
    info.pack(padx=14, pady=6, anchor="w")
    res = {"err": None}

    def work():
        try:
            done, t0 = 0, time.time()
            with open(src, "rb") as fi, open(part, "wb") as fo:
                while True:
                    chunk = fi.read(8 * 1024 * 1024)
                    if not chunk:
                        break
                    fo.write(chunk)
                    done += len(chunk)
                    rate = done / max(time.time() - t0, 0.1)
                    root.after(0, lambda d=done, r=rate: (bar.configure(value=d), info.configure(
                        text=f"{d / 1e9:.1f} of {total / 1e9:.1f} GB · about {max(0, (total - d) / max(r, 1)) / 60:.0f} min left")))
            os.replace(part, os.path.join(LOCAL, "emr.db"))
            for fn in ("patients.json", "manifest.json"):
                if os.path.isfile(os.path.join(SHARE_DATA, fn)):
                    shutil.copyfile(os.path.join(SHARE_DATA, fn), os.path.join(LOCAL, fn))
        except Exception as e:
            res["err"] = e
        root.after(0, root.destroy)

    threading.Thread(target=work, daemon=True).start()
    root.mainloop()
    if res["err"]:
        raise res["err"]


def running(port):
    try:
        with open(os.path.join(LOCAL, "server.json"), encoding="utf-8") as f:
            info = json.load(f)
        with urllib.request.urlopen(f"http://127.0.0.1:{info['port']}/api/hello", timeout=2) as r:
            if json.load(r).get("app") == "clinic-emr" and info["port"] == port:
                return info
    except Exception:
        pass
    return None


def main():
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("DaVita.ClinicEMRViewer")
    info = running(8791)
    if not info:  # not open yet on this PC: take the newest published copy first
        newer, local = update_needed()
        if newer:
            try:
                copy_snapshot(newer)
            except Exception as e:
                if not os.path.isfile(os.path.join(LOCAL, "emr.db")):
                    return message(f"Could not copy the Clinic EMR data from the TMs share:\n{e}", 0x10)
        elif not local:
            return message("The Clinic EMR data has not been published to the TMs share yet.\nTry again later.", 0x10)
        import clinic_emr as C  # after CLINIC_EMR_DATA / CLINIC_EMR_VIEWER are set
        import emr_core as E
        import wecare
        wecare.FILES_DIR = os.path.join(SHARE_DATA, "wecare")  # documents the main PC opened, read from the share
        page = os.path.join(SHARE_DATA, "emr.html")  # the main PC's current screens (published with the data)
        if os.path.isfile(page):
            C.PAGE = page
        dic = os.path.join(SHARE_DATA, "Parameter dictionary.xlsx")
        if os.path.isfile(dic):
            E.dictionary_path = lambda: dic
        threading.Thread(target=C.service, daemon=True).start()
        for _ in range(120):
            time.sleep(0.25)
            info = running(8791)
            if info:
                break
    if not info:
        return message("Clinic EMR Viewer could not start.", 0x10)
    import webview
    ua = f"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) ClinicEMR-Window/{info['token']}"
    webview.create_window("Clinic EMR (view-only)", f"http://127.0.0.1:{info['port']}/?t={info['token']}",
                          width=1500, height=950, min_size=(900, 600), confirm_close=False)
    icon = os.path.join(HERE, "logo.ico")
    webview.start(gui="edgechromium", private_mode=False, storage_path=os.path.join(LOCAL, "window"),
                  icon=icon if os.path.exists(icon) else None, user_agent=ua)


if __name__ == "__main__":
    main()
