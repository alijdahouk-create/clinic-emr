"""Files & folders panel (server side): every outside file / folder Clinic EMR reads or writes, in one list, so when
one moves the clinic can see it, point the program to the new place or open it in File Explorer.

The paths live in the same settings.json keys the setup wizard (setup_wizard.py) uses - nothing is duplicated; a new
path is checked (exists, a workbook must open) before it is written. Browse dialogs run as a small separate python
process so the service never blocks. (Pattern taken from My Patients, mp_app.py.)
"""
import datetime as dt, os, subprocess, sys
from concurrent.futures import ThreadPoolExecutor

import emr_core as E

WORKBOOK_EXT = {".xlsx", ".xlsm", ".xltm", ".xltx", ".xls"}

# key (= settings.json key), label, kind, what it is used for.  kind: file | folder | folders (a list) | fixed (shown only)
SOURCES = [
    ("roots", "Shared folder(s) with the extracts", "folders", "the clinic's shared folder: N7 extracts, patient documents, doctors' files - scanned every few minutes"),
    ("master_db", "Patient list (Excel / Swidi DB)", "file", "every patient in it is in the census (status, shift, physician...)"),
    ("lab_dirs", "Lab capture folder(s)", "folders", "folders where lab captures are saved - any sheet there with IDs + lab columns counts"),
    ("score_cards_dir", "Score card folder (Master Log sources)", "folder", "monthly score cards: lab values and the KPI score card"),
    ("alborg_fetcher", "Al Borg fetcher folder", "folder", "the program that fetches Al Borg labs (alborg_fetch.py)"),
    ("alborg_out_dir", "Al Borg output folder", "folder", "where the fetcher writes All_Patients_Labs.xlsx (never Downloads)"),
    ("alborg_file", "Al Borg results file", "fixed", "the lab results file Clinic EMR reads (All_Patients_Labs.xlsx in the output folder)"),
    ("urgent_labs_dir", "Urgent lab requests folder", "folder", "repeat requests ('Test to do' + 'Date To do the Test'): the KPI tab counts repeats requested per KPI - read only, never a lab result"),
    ("rx_template", "Prescription template (Prescription_Arabic.xlsx)", "file", "Excel prescription template with logos; without it a plain page is printed"),
    ("parameter_dictionary", "Parameter dictionary", "file", "which extract names feed each row of the flow sheet (you edit it in Excel)"),
    ("publish_dir", "Viewer copy folder (publish)", "folder", "view-only copy for the other TMs: database snapshot, written at most hourly"),
    ("_data", "Clinic EMR data folder", "fixed", "settings.json, the database, logs, WeCare documents - kept on this PC, never on the share"),
    ("_rx_out", "Prescriptions saved in", "fixed", "a copy of every printed prescription"),
    ("_names", "Name index (Documents\\Clinic EMR)", "fixed", "the patient name index and Excel exports written for you"),
]


def _fixed(key, s):
    import rx_excel
    if key == "alborg_file":
        return s.get("alborg_file") or ""
    if key == "_data":
        return os.path.normpath(E.DATA_DIR)
    if key == "_rx_out":
        return os.path.normpath(rx_excel.OUT_DIR)
    if key == "_names":
        return os.path.join(rx_excel._documents(), "Clinic EMR")
    return ""


def _stat(path):
    if not path:
        return {"exists": False, "modified": ""}
    try:
        st = os.stat(path)
        return {"exists": True, "modified": dt.datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M")}
    except OSError:
        return {"exists": False, "modified": ""}


def _value(key, s):
    if key == "parameter_dictionary":
        return E.dictionary_path()
    return s.get(key)


def sources():
    s = E.load_settings()
    rows = []
    for key, label, kind, use in SOURCES:
        if kind == "fixed":
            vals = [_fixed(key, s)]
        elif kind == "folders":
            vals = list(s.get(key) or []) or [""]
        else:
            vals = [_value(key, s) or ""]
        for i, v in enumerate(vals):
            rows.append({"key": key, "index": i if kind == "folders" else None, "label": label, "kind": kind, "use": use,
                         "path": v, "can_add": kind == "folders" and v != "" and i == len(vals) - 1,
                         "can_remove": kind == "folders" and v != ""})
    with ThreadPoolExecutor(8) as ex:  # a dead share is slow to answer: ask for all paths at once
        for r, st in zip(rows, ex.map(lambda r: _stat(r["path"]), rows)):
            r.update(st)
    return rows


def _python():
    exe = sys.executable
    return exe[:-len("pythonw.exe")] + "python.exe" if exe.lower().endswith("pythonw.exe") else exe


def browse_path(kind, start):
    """Windows 'Open' (file) or 'Choose folder' dialog in its own small process. '' when cancelled."""
    start = start or ""
    start = start if os.path.isdir(start) else (os.path.dirname(start) if os.path.isdir(os.path.dirname(start)) else os.path.expanduser("~"))
    pick = ("f.askdirectory(parent=r,title='Choose the folder',initialdir=sys.argv[1])" if kind == "folder" else
            "f.askopenfilename(parent=r,title='Choose the file',initialdir=sys.argv[1])")
    code = ("import sys,tkinter,tkinter.filedialog as f;r=tkinter.Tk();r.withdraw();r.attributes('-topmost',True);"
            f"p={pick};sys.stdout.buffer.write((p or '').encode('utf-8'))")
    r = subprocess.run([_python(), "-c", code, start], capture_output=True, timeout=600, creationflags=0x08000000)
    out = r.stdout.decode("utf-8", "replace").strip()
    return os.path.normpath(out) if out else ""


def _check_workbook(path):
    ext = os.path.splitext(path)[1].lower()
    if ext not in WORKBOOK_EXT:
        return
    try:
        for _name, rows in E.read_sheets(path, ext):
            next(iter(rows), None)
            break
    except Exception as e:
        raise ValueError(f"That file doesn't open as an Excel workbook ({type(e).__name__}: {str(e)[:120]}): {path}")


def set_source(d):
    """Change one path. d = {key, index?, browse: true | path: '...', add?, remove?}. Returns {path} or {cancelled}.
    The caller makes the service read again."""
    key = d.get("key")
    spec = next((x for x in SOURCES if x[0] == key), None)
    if not spec or spec[2] == "fixed":
        raise ValueError("this item can't be changed here")
    kind = spec[2]
    s = E.load_settings()
    idx = d.get("index") or 0
    if d.get("remove"):
        lst = list(s.get(key) or [])
        if kind != "folders" or idx >= len(lst):
            raise ValueError("nothing to remove")
        gone = lst.pop(idx)
        E.save_settings(**{key: lst})
        return {"path": "", "removed": gone}
    cur = s.get(key)
    if kind == "folders":
        lst = list(cur or [])
        old = lst[idx] if idx < len(lst) else ""
    else:
        old = _value(key, s) or ""
    path = browse_path("file" if kind == "file" else "folder", old) if d.get("browse") else (d.get("path") or "")
    if not path:
        return {"cancelled": True}
    path = os.path.normpath(str(path).strip().strip('"'))
    if kind == "file":
        if not os.path.isfile(path):
            raise ValueError("That file doesn't exist: " + path)
        _check_workbook(path)
    else:
        if not os.path.isdir(path):
            raise ValueError("That folder doesn't exist: " + path)
        try:
            os.listdir(path)
        except OSError as e:
            raise ValueError(f"That folder can't be opened ({e.strerror or e}): {path}")
        if key == "alborg_fetcher":
            import alborg
            if not alborg.fetch_script(path):
                raise ValueError("That folder has no alborg_fetch.py (the Al Borg fetcher): " + path)
    if key == "alborg_out_dir":
        import alborg  # copies the lab archive over when the new folder has none, refuses Downloads
        try:
            alborg.set_out_dir(path)
        except OSError as e:
            raise ValueError(str(e))
    elif kind == "folders":
        if d.get("add") or idx >= len(lst):
            lst.append(path)
        else:
            lst[idx] = path
        E.save_settings(**{key: lst})
    else:
        E.save_settings(**{key: path})  # the column choices (master_sheet / master_map) stay: it is usually the same file moved
    return {"path": path, "master_changed": key == "master_db"}


def open_path(d):
    """Show the file in File Explorer (selected), or open the folder."""
    row = next((x for x in sources() if x["key"] == d.get("key") and (x["index"] or 0) == (d.get("index") or 0)), None)
    p = row["path"] if row else ""
    if not p:
        raise ValueError("no path set")
    if os.path.isfile(p):
        subprocess.Popen(["explorer", "/select,", p])
    elif os.path.isdir(p):
        os.startfile(p)
    elif os.path.isdir(os.path.dirname(p)):
        os.startfile(os.path.dirname(p))
    else:
        raise ValueError("Not found: " + p)
    return {}
