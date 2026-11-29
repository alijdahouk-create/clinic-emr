"""Setup wizard (server side): what a new clinic tells Clinic EMR the first time it opens, one step at a time.

Clinic name -> shared folder with the extracts -> the patient list (any Excel: which column is the ID, name,
status...) -> where lab captures are saved -> WeCare login (optional). Everything ends up in settings.json; the
scanner then reads the folder. Al Borg is not part of it: only the owner can activate it (license.py).
"""
import os, re, subprocess, sys

import emr_core as E

ROLES = ["id", "name", "status", "shift", "physician", "sex", "modality", "allergy", "diagnosis"]
GUESS = {"name": r"^(patient ?)?name|full ?name|name_?\(n7\)", "status": r"status|state", "shift": r"shift|session time",
         "physician": r"physician|doctor|^dr\b|consultant", "sex": r"^sex$|gender", "modality": r"modality|^hdf$|^mode$",
         "allergy": r"allerg", "diagnosis": r"diagnos|cause of esrd"}


def _python():
    exe = sys.executable
    return exe[:-len("pythonw.exe")] + "python.exe" if exe.lower().endswith("pythonw.exe") else exe


def _dialog(code, start):
    r = subprocess.run([_python(), "-c", code, start or ""], capture_output=True, text=True,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return os.path.normpath(r.stdout.strip()) if r.stdout.strip() else ""


def pick_folder(title, start=""):
    """A Windows folder picker, on top of the EMR window."""
    return _dialog("import sys, tkinter as tk; from tkinter import filedialog; r = tk.Tk(); r.withdraw(); "
                   "r.attributes('-topmost', True); "
                   f"p = filedialog.askdirectory(title={title!r}, initialdir=sys.argv[1] or None, parent=r); print(p or '')", start)


def pick_file(title, start=""):
    """A Windows file picker for Excel files."""
    return _dialog("import sys, tkinter as tk; from tkinter import filedialog; r = tk.Tk(); r.withdraw(); "
                   "r.attributes('-topmost', True); "
                   f"p = filedialog.askopenfilename(title={title!r}, initialdir=sys.argv[1] or None, parent=r, "
                   "filetypes=[('Excel', '*.xlsx *.xlsm *.xltm *.xls *.csv'), ('All files', '*.*')]); print(p or '')", start)


def _id_of(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return E.ID_RE.search(str(v or "")) is not None


def inspect(path):
    """The sheets of a patient Excel: the header row, a few example rows, and a guess of which column is what.
    Swidi DB (its own column names) is recognised and read as it is."""
    ext = os.path.splitext(path)[1].lower()
    out = []
    for name, rows in E.read_sheets(path, ext):
        rows = [list(r) for _, r in zip(range(60), rows)]
        best = None  # the header = a row of names, followed by rows whose same column holds 10-digit IDs
        for i, r in enumerate(rows[:30]):
            names = [str(c).strip() if c is not None else "" for c in r]
            if sum(1 for c in names if c and not _id_of(c)) < 1:
                continue
            below = rows[i + 1:i + 26]
            # only columns that have a name in this row (a title line above the real header has none)
            hits = [sum(1 for b in below if j < len(b) and _id_of(b[j])) if names[j] else 0 for j in range(len(names))]
            score = (max(hits) if hits else 0, sum(1 for c in names if c))
            if score[0] >= 1 and (best is None or score > best[4]):
                best = (i, names, score[0], hits.index(score[0]), score)
        if not best:
            continue
        i, names, n, id_col, _ = best
        guess = {"id": names[id_col]}
        for role, rx in GUESS.items():
            hit = next((h for h in names if h and re.search(rx, h, re.I) and h not in guess.values()), None)
            if hit:
                guess[role] = hit
        sample = [[("" if c is None else str(c))[:40] for c in r[:len(names)]] for r in rows[i + 1:i + 4]]
        out.append({"sheet": name, "columns": [h for h in names], "guess": guess, "sample": sample, "ids": n,
                    "swidi": {"Name_(N7)", "1ry_physician", "Join"} <= set(names)})
    out.sort(key=lambda s: -s["ids"])
    return out


def values(path, sheet, column):
    """The different values in one column (e.g. the statuses: Active, Died, Transferred...)."""
    ext = os.path.splitext(path)[1].lower()
    seen = {}
    for name, rows in E.read_sheets(path, ext):
        if name != sheet:
            continue
        idx = None
        for r in rows:
            cells = [str(c).strip() if c is not None else "" for c in r]
            if idx is None:
                if column in cells:
                    idx = cells.index(column)
                continue
            if idx < len(cells) and cells[idx]:
                seen[cells[idx]] = seen.get(cells[idx], 0) + 1
        break
    return sorted(seen.items(), key=lambda x: -x[1])[:40]


def current():
    s = E.load_settings()
    keys = ("setup_done", "clinic_name", "roots", "master_db", "master_sheet", "master_map", "active_values",
            "lab_dirs", "lab_n7_extract", "score_cards_dir", "wecare_url")
    return {k: s.get(k) for k in keys}


def save(d):
    """Save the wizard's answers; the patient list and the lab folders are read again on the next pass."""
    ch = {}
    if "clinic_name" in d:
        ch["clinic_name"] = str(d["clinic_name"]).strip()[:120]
    if "roots" in d:
        ch["roots"] = [os.path.normpath(p) for p in d["roots"] if str(p).strip()]
    if "master_db" in d:
        ch["master_db"] = os.path.normpath(d["master_db"]) if d["master_db"] else ""
        ch["master_sheet"] = str(d.get("master_sheet") or "")
        ch["master_map"] = {k: v for k, v in (d.get("master_map") or {}).items() if k in ROLES and v}
        ch["active_values"] = [str(v) for v in d.get("active_values") or []]
    if "lab_dirs" in d:
        ch["lab_dirs"] = [os.path.normpath(p) for p in d["lab_dirs"] if str(p).strip()]
    for k in ("lab_n7_extract",):
        if k in d:
            ch[k] = bool(d[k])
    if "score_cards_dir" in d:
        ch["score_cards_dir"] = os.path.normpath(d["score_cards_dir"]) if d["score_cards_dir"] else ""
    if "wecare_url" in d and str(d["wecare_url"]).strip().startswith("http"):
        import wecare
        ch["wecare_url"] = wecare.origin(d["wecare_url"])  # only http://server:port, whatever page was copied
        wecare.BASE = ch["wecare_url"]  # used from the next sign-in on, no restart needed
    if d.get("finish"):
        ch["setup_done"] = True
    E.save_settings(**ch)
    return current()
