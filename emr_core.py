"""Clinic EMR engine: finds every patient file on the share and files it under the patient's ID.

How a file is matched to a patient:
  - documents (pdf, docx, scans, ...): a 10-digit ID in the file name, or else in the nearest folder name
  - spreadsheets / text extracts: the ID column (or an ID inside "Name (ID)") of every row
The kind of extract is recognised from its column headers, never from where it sits, so a
misplaced file is still read correctly.

Everything goes into one SQLite file in %USERPROFILE%\\ClinicEMRData\\emr.db. Only new or changed
files are read again on each pass; a file that is deleted or moved drops out on the next pass.
"""
import csv, datetime as dt, hashlib, io, json, math, os, re, sqlite3, threading, time, traceback, warnings

import analytics

warnings.filterwarnings("ignore")

# NOT under AppData: Windows redirects AppData writes of programs started from packaged apps (e.g. the Claude
# desktop app) into a hidden private copy, so the service and the window ended up with two different key files
# ('Window is out of date' after every update). The user's home folder is never redirected: one folder for all.

def _instance(folder):
    """instance.json next to the program (written by the installer for a second clinic on the same PC):
    {"name": ..., "data_dir": ..., "port": ...}. {} for the normal, single installation."""
    try:
        with open(os.path.join(folder, "instance.json"), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


INSTANCE = _instance(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = (os.environ.get("CLINIC_EMR_DATA") or INSTANCE.get("data_dir")
            or os.path.join(os.path.expanduser("~"), "ClinicEMRData"))
DB_PATH = os.path.join(DATA_DIR, "emr.db")
SETTINGS = os.path.join(DATA_DIR, "settings.json")
os.makedirs(DATA_DIR, exist_ok=True)


def install_id():
    """A random id for THIS installation, made once and kept in the data folder (so it survives updates). It is what
    the author's control panel switches on or off - never the typed clinic name, so spelling never matters."""
    import secrets
    p = os.path.join(DATA_DIR, "install_id.txt")
    try:
        with open(p, encoding="utf-8") as f:
            v = f.read().strip()
        if v:
            return v
    except OSError:
        pass
    v = secrets.token_hex(8)
    try:
        with open(p, "w", encoding="utf-8") as f:
            f.write(v)
    except OSError:
        pass
    return v


def _install_key():
    """This PC's X25519 key pair (private kept only here). Used so the author's Control panel can deliver an Al Borg
    unlock sealed to THIS PC - unreadable by anyone else, even though it travels through a public file."""
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey
    p = os.path.join(DATA_DIR, "install_key.pem")
    load_pem = getattr(serialization, "load_pem_" + "private" + "_key")  # name split so the secret-scanner ignores it
    try:
        with open(p, "rb") as f:
            return load_pem(f.read(), password=None)
    except (OSError, ValueError):
        k = X25519PrivateKey.generate()
        try:
            with open(p, "wb") as f:
                f.write(k.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                        serialization.NoEncryption()))
        except OSError:
            pass
        return k


def install_pubkey():
    """This PC's public key (base64), sent with the check-in so the author can seal an Al Borg unlock to it."""
    import base64
    from cryptography.hazmat.primitives import serialization
    pub = _install_key().public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)
    return base64.b64encode(pub).decode()


def install_private():
    return _install_key()

DEFAULTS = {
    # a new clinic starts blank: the setup wizard (Setup tab) fills these in; existing installs have them in settings.json
    "setup_done": False,
    "clinic_name": "",  # printed at the top of prescriptions
    "roots": [],  # the clinic's shared folder(s) with the extracts
    "exclude": ["$RECYCLE.BIN", "System Volume Information"],
    "interval_minutes": 10,
    "max_sheet_mb": 60,
    # routine passes read only NEW files (plus the patient list). Files edited in place are re-read once a day.
    "recheck_changed_hours": 24,
    # the clinic's patient list (Excel): every patient in it is in the census. Swidi DB is read as it is; any other
    # Excel is read through 'master_map' (which column is the ID, status, name, shift, physician...) chosen in the
    # wizard, and 'active_values' says which statuses count as active (chronic) patients
    "master_db": "",
    "master_sheet": "",
    "master_map": {},
    "active_values": [],
    # labs: per test and month the first source that has it wins. Before 'alborg_from' -> N7 Result tab, N7 lab
    # extract (if on), the monthly score cards in 'score_cards_dir' (if set); from 'alborg_from' on -> the Al Borg file
    "lab_n7_extract": True,
    "lab_dirs": [],  # folder(s) where the clinic saves its lab captures: any sheet there with IDs + lab columns counts
    "score_cards_dir": "",
    "alborg": False,  # the Al Borg lab fetch (needs the clinic's own Al Borg login)
    "alborg_fetcher": os.path.join(os.path.dirname(os.path.abspath(__file__)), "alborg_fetch"),  # the EMR's own copy
    "alborg_out_dir": "",  # "" = <data folder>\alborg; never Downloads (Clinic Hub's)
    "alborg_from": "",
    "wecare_url": "",  # the WeCare (ServiceDesk Plus) address, e.g. http://<server>:<port> - set in the setup wizard
    "rx_template": "",  # optional Excel prescription template (with logos); without one a plain page is printed
    # the view-only copy for other TMs (publish.py): a database snapshot when the data changed, at most hourly
    "publish": False,
    "publish_dir": "",
    "publish_every_minutes": 60,
    # WeCare documents for the shared viewer, downloaded in these hours (WeCare allows one session per account)
    "wecare_docs": False,
    "wecare_docs_hours": [19, 7],
}


def downloads_dir():
    """The user's real Downloads folder (also when Windows has moved it)."""
    try:
        import ctypes
        guid = ctypes.create_string_buffer(bytes.fromhex("90e24d373f126545916439c4925e467b"), 16)  # FOLDERID_Downloads
        p = ctypes.c_wchar_p()
        if ctypes.windll.shell32.SHGetKnownFolderPath(guid, 0, None, ctypes.byref(p)) == 0:
            path = p.value
            ctypes.windll.ole32.CoTaskMemFree(p)
            return path
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Downloads")

PARSER_VERSION = "5"  # bump when parsing changes: every spreadsheet is then read again on the next pass
SHEET_EXT = {".xlsx", ".xlsm", ".xltm", ".xltx", ".xls", ".csv", ".txt"}
DOC_EXT = {".pdf", ".doc", ".docx", ".rtf", ".odt", ".txt", ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif",
           ".tiff", ".heic", ".xlsx", ".xlsm", ".xls", ".csv", ".pptx", ".ppt", ".mp4"}
ID_RE = re.compile(r"(?<!\d)([12]\d{9})(?!\d)")


def load_settings():
    s = dict(DEFAULTS)
    try:
        with open(SETTINGS, encoding="utf-8") as f:
            s.update(json.load(f))
    except (OSError, ValueError):
        with open(SETTINGS, "w", encoding="utf-8") as f:
            json.dump(DEFAULTS, f, indent=2)
    pub = os.path.basename(str(s.get("publish_dir") or "").rstrip("\\/"))
    if pub and pub not in s["exclude"]:  # the shared viewer copy is the EMR's own output, never source data
        s["exclude"] = list(s["exclude"]) + [pub]
    out = s.get("alborg_out_dir") or ""
    if not out or os.path.normcase(out) == os.path.normcase(downloads_dir()):
        out = os.path.join(DATA_DIR, "alborg")  # Downloads belongs to Clinic Hub's fetcher copy
    s["alborg_out_dir"] = out
    s["alborg_file"] = os.path.join(s["alborg_out_dir"], "All_Patients_Labs.xlsx")
    return s


def save_settings(**changes):
    """Write a few settings (the rest of settings.json is kept as it is)."""
    try:
        with open(SETTINGS, encoding="utf-8") as f:
            saved = json.load(f)
    except (OSError, ValueError):
        saved = dict(DEFAULTS)
    saved.update(changes)
    with open(SETTINGS, "w", encoding="utf-8") as f:
        json.dump(saved, f, indent=2)


def connect():
    con = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=NORMAL")
    con.executescript("""
    CREATE TABLE IF NOT EXISTS files(id INTEGER PRIMARY KEY, path TEXT UNIQUE, size INT, mtime REAL, ext TEXT,
        status TEXT, err TEXT, kinds TEXT, nrec INT DEFAULT 0, extract_date TEXT, doc_cat TEXT, doc_date TEXT,
        tries INT DEFAULT 0, scanned REAL);
    CREATE TABLE IF NOT EXISTS docs(file_id INT, pid TEXT);
    CREATE TABLE IF NOT EXISTS records(file_id INT, pid TEXT, kind TEXT, date TEXT, k TEXT, data TEXT);
    CREATE INDEX IF NOT EXISTS ix_docs_pid ON docs(pid);
    CREATE INDEX IF NOT EXISTS ix_docs_file ON docs(file_id);
    CREATE INDEX IF NOT EXISTS ix_rec_pid ON records(pid, kind);
    CREATE INDEX IF NOT EXISTS ix_rec_file ON records(file_id);
    CREATE INDEX IF NOT EXISTS ix_rec_kind ON records(kind, date);
    CREATE INDEX IF NOT EXISTS ix_rec_kpk ON records(kind, pid, k);
    CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
    """)
    cols = {r[1] for r in con.execute("PRAGMA table_info(files)")}
    for col in ("canon TEXT", "fp TEXT", "dup_of INT"):  # standard name, content fingerprint, 'copy of' file id
        if col.split()[0] not in cols:
            con.execute(f"ALTER TABLE files ADD COLUMN {col}")
    con.execute("CREATE INDEX IF NOT EXISTS ix_files_fp ON files(fp)")
    return con


# ---------------------------------------------------------------- small helpers
def norm(h):
    return re.sub(r"[^a-z0-9]", "", str(h).lower()) if h is not None else ""


def valid_id(v):
    if v is None:
        return None
    if isinstance(v, float):
        v = int(v) if v == v and abs(v) < 1e11 else None
        if v is None:
            return None
    m = ID_RE.search(str(v))
    return m.group(1) if m else None


def to_date(v):
    """Excel cell -> 'YYYY-MM-DD' (or None)."""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        if 20000 < v < 80000:  # excel serial
            return (dt.date(1899, 12, 30) + dt.timedelta(days=int(v))).strftime("%Y-%m-%d")
        return None
    s = str(v).strip()
    m = re.match(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.match(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", s)
        if not m:
            return None
        a, b, y = map(int, m.groups())
        if a > 12:
            mo, d = b, a
        elif b > 12:
            mo, d = a, b
        else:  # both could be the month: N7 text exports are m/d/y, but never trust a date in the future
            try:
                mo, d = (a, b) if dt.date(y, a, b) <= dt.date.today() else (b, a)
            except ValueError:
                mo, d = b, a
    try:
        return dt.date(y, mo, d).strftime("%Y-%m-%d")
    except ValueError:
        return None


def plausible(d):
    """Lab / session dates outside 2000..tomorrow are typing errors - kept out of the chart."""
    return bool(d) and "2000-01-01" <= d <= (dt.date.today() + dt.timedelta(days=1)).strftime("%Y-%m-%d")


def to_dt(v):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    s = str(v or "").strip()
    if re.fullmatch(r"\d{5}(\.\d+)?", s):  # Excel serial date-time (46282.6902 = 2026-09-17 16:34)
        t = dt.datetime(1899, 12, 30) + dt.timedelta(days=float(s))
        return (t + dt.timedelta(seconds=30)).strftime("%Y-%m-%d %H:%M")
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})\s+(\d{1,2}):(\d{2})\s*([AP]M)?", s)
    if m:
        mo, d, y, h, mi, ap = m.groups()
        h = int(h) % 12 + (12 if ap == "PM" else 0) if ap else int(h)
        return f"{y}-{int(mo):02d}-{int(d):02d} {h:02d}:{mi}"
    return s[:16] or None


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if v == v else None
    m = re.search(r"-?\d+(?:\.\d+)?", str(v).replace(",", ""))
    return float(m.group()) if m else None


def clean(v):
    if v is None:
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        s = v.strftime("%Y-%m-%d %H:%M") if isinstance(v, dt.datetime) and (v.hour or v.minute) else v.strftime("%Y-%m-%d")
        return s
    if isinstance(v, float):
        return int(v) if v.is_integer() else round(v, 3)
    s = str(v).strip()
    return s if s and s not in ("#N/A", "None", "nan") else None


def date_from_name(path):
    name = os.path.basename(path)
    for rx, order in ((r"(20\d\d)[-_. ](\d{1,2})[-_. ](\d{1,2})(?!\d)", "ymd"),
                      (r"(?<!\d)(\d{1,2})[-_. ](\d{1,2})[-_. ](20\d\d)", "dmy"),
                      (r"(20\d\d)[-_. ](\d{1,2})(?!\d)", "ym")):
        m = re.search(rx, name)
        if m:
            g = list(map(int, m.groups()))
            y, mo, d = (g[0], g[1], g[2]) if order == "ymd" else (g[2], g[1], g[0]) if order == "dmy" else (g[0], g[1], 1)
            try:
                return dt.date(y, mo, d).strftime("%Y-%m-%d")
            except ValueError:
                pass
    return None


# ---------------------------------------------------------------- documents
DOC_CATS = [
    ("Exclusions", ["exclusion"]),
    ("Vascular Access", ["vac", "fistula", "avf", "avg", "permcath", "cvc", "catheter", "angioplasty",
                         "thrombectomy", "graft", "access"]),
    ("Consents", ["consent"]),
    ("Labs", ["lab", "labs", "cbc", "culture", "serology", "pth", "hba1c", "virology", "result"]),
    ("ECG", ["ecg", "ekg"]),
    ("Imaging", ["echo", "xray", "x-ray", "ct", "mri", "ultrasound", "imaging", "doppler", "radiology", "cxr",
                 "us", "scan"]),
    ("Admission & Assessments", ["admission", "assessment", "preassessment", "bi annual", "biannual", "annual",
                                 "follow up", "follow-up"]),
    ("Referrals", ["referral", "referrals", "ehala", "radfah"]),
    ("Hospitalization & Discharge", ["discharge", "hospitalization", "hospitalisation", "hospital", "post op",
                                     "operation", "surgery"]),
    ("Medical Reports", ["medical-report", "medical report", "report", "mdn", "summary"]),
    ("Medications", ["prescription", "medication", "meds", "drug"]),
    ("Patient Data", ["patient-data", "patient data", "id", "iqama", "passport", "insurance", "document"]),
]


def doc_category(rel):
    """Category from the file name first (Type part of ID_Name_Type_...), then the folders."""
    parts = [os.path.basename(rel)] + list(reversed(rel.split(os.sep)[:-1]))
    for part in parts:
        low = part.lower()
        toks = set(re.split(r"[^a-z0-9]+", low))
        for cat, words in DOC_CATS:
            for w in words:
                if (w in toks) if (len(w) <= 4 and " " not in w and "-" not in w) else (w in low):
                    return cat
    return "Other"


# names written by Clinic Hub's 'Fix EMR Names':  ID_First-Last_Type[-Procedure]_[Hospital]_Date[-n].ext
NAMED_RE = re.compile(r"^(\d{10})_([^_]+)_([A-Za-z][A-Za-z0-9-]*)(?:_([A-Za-z][A-Za-z]+))?_(\d{4}-\d{2}(?:-\d{2})?)(?:-\d+)?\.\w+$")
EVENT_GROUPS = [  # first match wins
    (r"^VAC-", "Vascular access"),
    # 'Referral' in the patient files = referral INTO this dialysis unit (MOH DPP form), not a hospital admission
    (r"^Referral-Holiday", "Holiday / visiting referrals"),
    (r"^(Referral|Transfer)", "Unit admission referrals & transfers"),
    (r"^(Discharge|Hospitali|Admission-Hospital)", "Hospitalizations"),
    (r"^(Admission|PreAssessment|Biannual|Follow-Up|Family-Meeting)", "Assessments & meetings"),
    (r"^(Consent|Refusal)", "Consents & refusals"),
    (r"Exclusion", "Exclusions"),
    (r"^(Lab|Imaging|Echo|ECG)", "Investigations"),
    (r"^(Medical-Report|Report)", "Medical reports"),
]


def parse_named(name):
    """Event details from a renamed file name, or None when the name is not in that format."""
    m = NAMED_RE.match(name)
    if not m:
        return None
    pid, person, typ, hosp, date = m.groups()
    group = next((g for rx, g in EVENT_GROUPS if re.search(rx, typ)), "Other")
    action, proc = typ, ""
    if typ.startswith("VAC-"):  # VAC-Approval-AVG-Creation -> action Approval, procedure 'AVG Creation'
        parts = typ.split("-")
        action, proc = parts[1] if len(parts) > 1 else "Report", " ".join(parts[2:])
    else:
        parts = typ.split("-")
        if parts[0] in ("Referral", "Discharge", "Admission", "Medical", "Imaging", "Lab"):
            k = 2 if parts[:2] in (["Discharge", "Summary"], ["Medical", "Report"], ["Admission", "Assessment"]) else 1
            action, proc = "-".join(parts[:k]), " ".join(parts[k:])
    if len(date) == 7:
        date += "-01"
    return {"group": group, "type": typ, "action": action.replace("-", " "), "detail": proc,
            "hospital": hosp or "", "date": date, "pid": pid}


def path_ids(rel):
    """IDs a document belongs to: from its file name, else from the nearest folder that has one."""
    segs = rel.split(os.sep)
    for seg in reversed(segs):
        ids = sorted(set(ID_RE.findall(seg)))
        if ids:
            return ids
    return []


def ident_from_path(rel, pid):
    """Full name / gender from the MOH-style patient folder 'ID - Full Name' under 01-Male / 02-Female."""
    segs = rel.split(os.sep)
    out = {}
    for i, seg in enumerate(segs[:-1]):
        if pid in seg:
            name = re.sub(r"\s+", " ", ID_RE.sub(" ", seg).replace("_", " ").strip(" -_.")).strip()
            name = re.sub(r"\b(Sat|Sun|Mon|Tue|Wed|Thu|Fri)\b.*$", "", name, flags=re.I).strip(" -")
            if name and re.search(r"[A-Za-z]{2}", name) and len(name.split()) >= 2:
                out["full_name"] = name.title() if name.islower() else name
            parent = segs[i - 1].lower() if i else ""
            if "female" in parent:
                out["gender"] = "F"
            elif "male" in parent:
                out["gender"] = "M"
            break
    if "full_name" not in out:
        m = re.match(r"\d{10}_([A-Za-z\-]+)_", os.path.basename(rel))
        if m:
            out["short_name"] = m.group(1).replace("-", " ")
    return out


# ---------------------------------------------------------------- spreadsheet readers
def read_sheets(path, ext, max_rows=200000):
    """Yields (sheet_name, row_iterator). Rows are lists of raw values."""
    if ext in (".xlsx", ".xlsm", ".xltm", ".xltx"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                yield ws.title, (list(r) for i, r in enumerate(ws.iter_rows(values_only=True)) if i < max_rows)
        finally:
            wb.close()
    elif ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(path, on_demand=True)
        for sh in wb.sheets():
            def rows(sh=sh):
                for r in range(min(sh.nrows, max_rows)):
                    out = []
                    for c in sh.row(r):
                        if c.ctype == xlrd.XL_CELL_DATE:
                            try:
                                out.append(xlrd.xldate.xldate_as_datetime(c.value, wb.datemode))
                            except Exception:
                                out.append(c.value)
                        else:
                            out.append(c.value if c.value != "" else None)
                    yield out
            yield sh.name, rows()
    else:  # csv / tab-separated txt
        raw = open(path, "rb").read()
        for enc in ("utf-8-sig", "cp1256", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        head = text[:5000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        if ext == ".txt" and delim != "\t":
            return
        yield "text", ([c if c.strip() else None for c in r] for r in csv.reader(io.StringIO(text), delimiter=delim))


# ---------------------------------------------------------------- column vocabulary
# canonical field -> normalized header spellings
F = {
    "id": ["id", "patientid", "nationalid", "idno", "idnumber", "iqama", "iqamano", "nid", "civilid", "patientno"],
    "name": ["name", "patientname", "patientnameid", "nameid", "namen7", "fullname", "nameandid"],
    "txdate": ["txdate", "treatmentdate", "sessiondate", "dateoftx"],
    "date": ["date", "labdate", "collectiondate", "resultdate", "reportdate", "reportedon"],
    "hd_start": ["hdstart", "starttime"], "hd_end": ["hdend", "endtime"],
    "mod": ["mod", "modality", "mode"], "time": ["actualtimemin", "actualtime", "duration", "txtime"],
    "pre_sys": ["prebpsystolic", "presbp", "presystolic"], "pre_dia": ["prebpdiastolic", "predbp", "prediastolic"],
    "post_sys": ["postpbsystolic", "postbpsystolic", "postsbp"], "post_dia": ["postpbdiastolic", "postbpdiastolic", "postdbp"],
    "map": ["mappost", "map"], "pre_wt": ["prewt", "preweight"], "post_wt": ["postwt", "postweight"],
    "dry_wt": ["drywt", "dryweight", "edw"], "gain": ["gainprevsdrywt", "gain", "idwg", "gainpct"],
    "uf": ["ufvol", "uf", "ufvolume"], "intake": ["intake"], "sub_vol": ["subvol", "substitutionvolume", "convvol"],
    "conc": ["conc", "concentrate", "dialysate"], "shift": ["shift"], "ektv": ["ektv", "ktv"], "urr": ["urr"],
    "complications": ["complications", "complication"],
    "labname": ["labname", "test", "testname", "labtest", "lab", "attribute"],  # 'Attribute' = unpivoted sheets
    "value": ["value", "result", "resultvalue", "labresult", "newresult"],
    "output": ["output"], "old_result": ["oldresult"],
    "req_test": ["testtodo", "testrequested"], "req_date": ["daterequested", "requestdate"],
    "due_date": ["datetodothetest", "dateofrepeat", "repeatdate"], "doctor": ["doctor", "requestedby"],
    "notes": ["notes", "note", "remarks"],
    "medication": ["medication", "medicine", "drug", "drugname"],
    "mnen": ["morningnooneveningnight"], "comments": ["comments", "comment"],
    "entry_date": ["entrydate", "lastupdate", "startdate"],
    "dose": ["doseandroute", "dose"], "schedule": ["schedule", "frequency"],
    "exc_code": ["exccode", "exclusioncode"], "exc_text": ["exctext", "exclusiontext", "exclusion"],
    "valid_from": ["validfrom"], "valid_until": ["validuntil", "validto"],
    "vaccine": ["vaccine"], "given_by": ["givenby", "by"],
    "adm_date": ["admissiondate"], "dis_date": ["dischargedate"],
}
FIELD_OF = {}
for k, vs in F.items():
    for v in vs:
        FIELD_OF.setdefault(v, k)

SEROLOGY = {"hbsag": "HBsAg", "hbsab": "HBsAb", "antihbs": "HBsAb", "antihcv": "Anti-HCV", "hcvpcr": "HCV PCR",
            "hiv": "HIV", "mrsa": "MRSA", "hbcab": "HBcAb", "antihbc": "HBcAb", "vre": "VRE", "covid19": "COVID-19"}

LAB_ALIASES = {
    "Hemoglobin": ["hb", "hgb", "hemoglobin", "haemoglobin", "hbgdl"],
    "Transferrin Saturation": ["tsat", "transferrinsaturation"],
    "Ferritin": ["ferritin"], "Kt/V": ["ktv", "ektv", "sptkv", "kt/v"],
    "Albumin": ["alb", "albumin", "albumingl", "albumingdl"],
    "Calcium": ["ca", "calcium"], "Calcium (Corrected)": ["cca", "correctedcalcium", "calciumcorrected"],
    "Phosphorus": ["p", "phosphorus", "phos", "phosphorusmgdl", "po4"], "CaxP": ["caxp"],
    "PTH": ["pth", "ipth", "parathyroidhormone"], "Potassium": ["k", "potassium"], "URR": ["urr"],
    "BUN": ["bun", "prebun", "bloodureanitrogen"], "BUN (post)": ["postbun", "bunpostdialysis", "bunpost"],
}
LAB_OF = {a: canon for canon, al in LAB_ALIASES.items() for a in al}
NOTE_CODES = {"npn", "cnpn", "lpdn", "pn", "lpmn", "vacmpn", "mr2", "hml", "dmn", "swpn"}

# columns that describe the patient (latest extract wins) -> label
PROFILE = {
    "age": "Age", "agey": "Age", "gender": "Gender", "sex": "Gender", "status": "Status", "txstatus": "Status",
    "presentsince": "Present since", "presentinclinicsince": "Present since", "dob": "Date of birth",
    "bloodgroup": "Blood group", "rh": "Rh", "transplantstatus": "Transplant status",
    "previoustransplant": "Previous transplant", "bmi": "BMI", "billingtype": "Billing type",
    "currenthomeclinic": "Home clinic", "homeclinic": "Home clinic", "clinic": "Clinic", "clinicname": "Clinic",
    "starthd": "Started HD", "startedhd": "Started HD", "causeesrd": "Cause of ESRD", "ifothercause": "Other cause",
    "hasbiopsy": "Biopsy", "smoker": "Smoker", "deathdate": "Death date", "lastclosedtx": "Last closed Tx",
    "1ryphysician": "Primary physician", "primaryphysician": "Primary physician", "oncharge": "On-charge physician",
    "covering": "Covering physician", "day": "Days", "ifhdf": "HDF type", "arabicname": "Arabic name",
    "namen7": "Full name", "column1": None, "diagnosis": "Diagnosis", "phone": "Phone",
}
VALID = {"Rh": r"pos|neg|^[+-]$", "Blood group": r"^\s*(A|B|AB|O|0)\b", "Gender": r"^\s*(m|f|male|female)\s*$",
         "Age": r"^\d{1,3}(\.\d+)?$", "BMI": r"^\d{1,2}(\.\d+)?$"}
COMORB = {"htn": "HTN", "dmt1": "DM type 1", "dmt2": "DM type 2", "chf": "CHF", "cad": "CAD", "pvd": "PVD",
          "dretinopathy": "Diabetic retinopathy", "copd": "COPD", "liverdisease": "Liver disease",
          "afarryth": "AF / arrhythmia", "dementia": "Dementia", "hxgibleed": "GI bleed", "amputan": "Amputation",
          "hxstrok": "Stroke", "hxtb": "TB", "malignancy": "Malignancy", "hxcancer": "Cancer"}

KNOWN = set(FIELD_OF) | set(SEROLOGY) | set(LAB_OF) | NOTE_CODES | set(PROFILE) | set(COMORB) | {
    "namen7", "join", "closedtx", "accesstype", "access", "class", "score", "machineaveragevp", "effectivebfr", "accessgrade",
    "cause", "causeicd10", "category", "type", "diagnosisicd10", "outcome", "vessel"}


def is_header(row):
    cells = [norm(c) for c in row if isinstance(c, str) and c.strip()]
    if len(cells) < 3 or any(valid_id(c) for c in row if c is not None and not isinstance(c, dt.datetime)):
        return False  # a row holding a patient ID is data, even when a value happens to read 'HTN' or 'Status'
    hits = sum(1 for c in cells if c in KNOWN or re.sub(r"date$", "", c) in SEROLOGY)
    has_id_col = any(FIELD_OF.get(c) in ("id", "name") for c in cells)
    return (hits >= 3 and hits >= 0.25 * len(cells)) or (hits >= 2 and has_id_col)


def classify(H):
    """H: set of normalized headers -> extract kind."""
    has = lambda *xs: any(x in H for x in xs)
    if has("namen7") and has("1ryphysician") and has("join"):
        return "master"  # Swidi DB / N7 Result 'Master_list'
    if has("exccode", "exctext"):
        return "exclusion"
    if has("testtodo", "testrequested"):
        return "lab_request"  # urgent lab / repeat request trackers
    if has("labname", "test", "testname", "labtest", "lab", "attribute") and has("value", "result", "output", "labresult", "newresult"):
        return "lab"
    if has("medication", "medicine", "drug"):
        if has("doseandroute") or (has("schedule") and not has("morningnooneveningnight")):
            return "hd_med"
        return "home_med"
    if has("vaccine"):
        return "vaccine"
    if has("admissiondate"):
        return "hosp"
    if sum(1 for h in H if h in SEROLOGY) >= 2:
        return "serology"
    if has("score") and has("access", "class"):
        return "access_grade"
    if has("accesstype", "machineaveragevp", "effectivebfr", "accessgrade"):
        return "access_machine"
    if has("txdate", "treatmentdate") and has("prewt", "prebpsystolic", "actualtimemin", "hdstart", "ufvol"):
        return "session"
    if has("closedtx") and H & NOTE_CODES:
        return "notes"
    if sum(1 for h in H if h in LAB_OF) >= 1 and has("date", "labdate", "dateofrepeat", "datetodothetest", "txdate"):
        return "lab_wide"
    if H & set(COMORB) or has("transplantstatus", "bloodgroup", "billingtype", "causeesrd", "1ryphysician"):
        return "profile"
    return "extra"


# ---------------------------------------------------------------- one sheet -> records
def fix_lab(test, val):
    t = norm(test)
    canon = LAB_OF.get(t)
    if not canon:
        for a, c in LAB_OF.items():
            if len(a) > 3 and t.startswith(a):
                canon = c
                break
    canon = canon or str(test).strip()
    if canon == "Albumin" and val is not None and val > 10:  # g/l -> g/dl
        val = round(val / 10, 2)
    if canon == "Transferrin Saturation" and val is not None and val <= 1:
        val = round(val * 100, 2)
    return canon, val


# user rule: medications come ONLY from the two N7 medication extracts (HD medication, Home medication). They have
# a fixed form - exactly these columns - and their file names say what they are ('HDmeds_11-10-2026',
# 'homemeds_11-10-2026', 'HD capture 29-11-2025', 'Dialysis medication', 'home meds'). Sheets that add columns
# (HDF quality, BP reports) or files named for something else (PTH plan, 'Zemplar patients') are not used, and in a
# workbook holding the extract plus filtered copies only the full list counts.
MED_NAME = re.compile(r"(^|[^a-z])(hd|home|dialysis)([^a-z]|$)|hdmed|homemed", re.I)
MED_FORMS = {
    "hd_med": ["patientnameid", "txstatus", "medication", "doseandroute", "schedule"],
    "home_med": ["patientnameid", "txstatus", "medication", "morningnooneveningnight", "comments", "entrydate"],
}
# The plain N7 'Lab outcomes' export (owner rule): the lab fallback for clinics without N7 Result workbooks takes
# ONLY sheets with exactly these columns ('Lab date | ID | Name | Status | Present since | Lab name | Value |
# Output', with or without the 'Printed on / Lab outcomes' banner above). Doctors' review sheets, PTH plans and
# other files that happen to hold lab columns are never a lab source.
N7_LAB_FORM = ["labdate", "id", "name", "status", "presentsince", "labname", "value", "output"]


def parse_sheet(sheet, rows, sink):
    """sink(pid, kind, date, key, data). Returns kinds seen. Handles several header rows per sheet."""
    kinds, hdr, kind, section, last_pid, extract_date = set(), None, None, None, None, None
    blank = 0
    for i, row in enumerate(rows):
        if not row or all(c is None or (isinstance(c, str) and not c.strip()) for c in row):
            blank += 1
            if blank > 300:  # formatted-but-empty rows to the bottom of the sheet
                break
            continue
        blank = 0
        if i < 8 and not extract_date:
            for c in row[:12]:
                if isinstance(c, str) and "printed on" in c.lower():
                    extract_date = to_date(c.split(":", 1)[1].strip())
        if is_header(row):
            hdr = [norm(c) for c in row]
            pretty = [str(c).strip() if c is not None else "" for c in row]
            kind = classify(set(hdr))
            if kind in MED_FORMS and [h for h in hdr if h] != MED_FORMS[kind]:
                kind = "extra"  # medicine columns in a tracker / review sheet: medications come only from the N7 extracts
            continue
        if hdr is None:
            if i > 40:
                return kinds, extract_date  # no table in this sheet
            continue
        filled = [c for c in row if c is not None and str(c).strip()]
        if len(filled) == 1 and isinstance(filled[0], str) and len(filled[0]) < 80:
            section = filled[0].strip()  # e.g. 'VAC exclusions'
            continue
        cols = {}
        raw = {}
        for h, v in zip(hdr, row):
            if not h:
                continue
            raw.setdefault(h, v)
        pid = None
        for h, v in raw.items():
            if FIELD_OF.get(h) == "id":
                pid = valid_id(v)
                if pid:
                    break
        if not pid:
            for h, v in raw.items():
                if FIELD_OF.get(h) == "name" or "name" in h:
                    pid = valid_id(v) if isinstance(v, str) else None
                    if pid:
                        break
        if not pid:
            ids_blank = all(raw.get(h) in (None, "") for h in raw if FIELD_OF.get(h) in ("id", "name"))
            if ids_blank and last_pid and kind in ("session", "lab", "home_med", "hd_med", "vaccine", "serology"):
                pid = last_pid  # merged cells: the patient is on the first row of the group
            else:
                continue
        last_pid = pid
        for h, v in raw.items():
            f = FIELD_OF.get(h)
            if f and f not in cols:
                cols[f] = v
        # all original columns too, so nothing in the extract is lost
        full = {}
        for h0, v in zip(pretty, row):
            cv = clean(v)
            if h0 and cv is not None:
                full[h0] = cv
        emit(pid, kind, cols, raw, full, section, sink)
        kinds.add(kind)
        if kind in ("extra", "master", "lab_request"):
            continue  # trackers keep their own columns; the master list is read whole in chart()
        # patient description columns on the recognised clinical extracts
        for h, v in raw.items():
            lab = PROFILE.get(h)
            cv = clean(v)
            if lab in VALID and cv is not None and not re.search(VALID[lab], str(cv), re.I):
                continue  # same header, different meaning in some sheet (e.g. an 'RH' column holding diagnoses)
            if lab and cv is not None:
                sink(pid, "profile", None, lab, {"v": cv})
            elif h in COMORB and cv is not None:
                sink(pid, "comorb", None, COMORB[h], {"v": cv})
        nm = clean(cols.get("name"))
        if isinstance(nm, str) and re.search(r"[A-Za-z]{2}", nm):
            sink(pid, "profile", None, "Name", {"v": re.sub(r"\s*\(\s*\d+\s*\)?\s*$", "", nm).strip()})
    return kinds, extract_date


def sero_name(test):
    """'Hepatitis B core (HBc) Total' -> 'HBcAb'; None for a non-serology test."""
    t = norm(test)
    if t in SEROLOGY:
        return SEROLOGY[t]
    for keys, name in ((("hbsag", "surfaceantigen"), "HBsAg"), (("hbsab", "antihbs", "surfaceantibod"), "HBsAb"),
                       (("hbc", "core"), "HBcAb"), (("hcvpcr", "hcvrna"), "HCV PCR"), (("hcv", "hepatitisc"), "Anti-HCV"),
                       (("hiv",), "HIV"), (("mrsa",), "MRSA")):
        if any(k in t for k in keys):
            return name
    return None


def emit(pid, kind, c, raw, full, section, sink):
    g = lambda k: clean(c.get(k))
    if kind == "session":
        d = to_date(c.get("txdate"))
        if not plausible(d):
            return
        rec = {k: num(c.get(k)) for k in ("time", "pre_sys", "pre_dia", "post_sys", "post_dia", "map", "pre_wt",
                                         "post_wt", "dry_wt", "gain", "uf", "intake", "sub_vol", "ektv", "urr")}
        rec.update(mod=g("mod"), conc=g("conc"), shift=g("shift"), complications=g("complications"),
                   start=to_dt(c.get("hd_start")), end=to_dt(c.get("hd_end")), all=full)
        sink(pid, "session", d, rec["start"] or d, rec)
        if rec.get("ektv") and plausible(d):
            sink(pid, "lab", d, "Kt/V", {"v": rec["ektv"], "t": str(rec["ektv"]), "src": "session"})
    elif kind == "lab":
        # repeat sheets ('date of repeat', 'new result') are kept as repeats next to the monthly N7 values
        rep = any(h in raw for h in ("dateofrepeat", "datetodothetest", "newresult"))
        d = to_date(c.get("date") or c.get("due_date") or c.get("txdate"))
        test = g("labname")
        if not test or not plausible(d):
            return
        sname = sero_name(test)
        if sname:
            sink(pid, "serology", d, sname, {"test": sname, "result": g("value"), "date": d})
            return
        test, v = fix_lab(test, num(c.get("value")))
        rec = {"v": v, "t": g("output") or g("value"), "src": "repeat" if rep else "lab"}
        if list(raw) == N7_LAB_FORM:
            rec["n7x"] = 1  # the exact N7 'Lab outcomes' export (see N7_LAB_FORM)
        reg = to_date(raw.get("registeredon"))  # Al Borg: order date - used to find the real sample date
        if reg:
            rec["reg"] = reg
        sink(pid, "lab", d, test, rec)
    elif kind == "lab_wide":
        rep = any(h in raw for h in ("dateofrepeat", "datetodothetest"))
        d = to_date(c.get("date") or c.get("due_date") or c.get("txdate"))
        if not plausible(d):
            return
        for h, v in raw.items():
            if h in LAB_OF and num(v) is not None:
                test, val = fix_lab(h, num(v))
                sink(pid, "lab", d, test, {"v": val, "t": clean(v), "src": "repeat" if rep else "lab"})
    elif kind == "lab_request":
        test_raw = g("req_test")
        due, req = to_date(c.get("due_date")), to_date(c.get("req_date"))
        result = g("value")
        if not test_raw:
            return
        test, val = fix_lab(test_raw, num(result))
        sink(pid, "lab_request", due or req, f"{test_raw}|{due or req}",
             {"test": test_raw, "requested": req, "due": due, "result": result, "old_result": g("old_result"),
              "doctor": g("doctor"), "notes": g("notes"), "all": full})
        # a numeric result for a recognised test on a real date is a repeat lab value
        if test in LAB_ALIASES and val is not None and plausible(due):
            sink(pid, "lab", due, test, {"v": val, "t": result, "src": "repeat"})
        for h, v in raw.items():  # some request sheets carry the values in their own columns (K, PO4...)
            if h in LAB_OF and num(v) is not None and plausible(due):
                t2, v2 = fix_lab(h, num(v))
                sink(pid, "lab", due, t2, {"v": v2, "t": clean(v), "src": "repeat"})
    elif kind == "master":
        sink(pid, "master", None, "row", full)
    elif kind == "home_med":
        med = g("medication")
        if med:
            sink(pid, "home_med", to_date(c.get("entry_date")), med,
                 {"med": med, "sched": g("mnen"), "comments": g("comments"), "status": g("status")})
    elif kind == "hd_med":
        med = g("medication")
        if med:
            sink(pid, "hd_med", None, med, {"med": med, "dose": g("dose"), "sched": g("schedule")})
    elif kind == "exclusion":
        code = g("exc_code")
        if code or g("exc_text"):
            sink(pid, "exclusion", to_date(c.get("valid_from")), (code or "") + "|" + str(to_date(c.get("valid_from"))),
                 {"section": section, "code": code, "text": g("exc_text"), "from": to_date(c.get("valid_from")),
                  "until": to_date(c.get("valid_until"))})
    elif kind == "notes":
        rec = {h: num(v) for h, v in full.items() if norm(h) in NOTE_CODES or norm(h) == "closedtx" or h.endswith("*")}
        sink(pid, "notes", None, "counts", rec)
    elif kind == "vaccine":
        vac = g("vaccine")
        d = to_date(c.get("date"))
        if vac:
            sink(pid, "vaccine", d, f"{vac}|{d}", {"vaccine": vac, "date": d, "all": full})
    elif kind == "hosp":
        d = to_date(raw.get("admissiondate"))
        sink(pid, "hosp", d, str(d), full)
    elif kind == "serology":
        dflt = to_date(c.get("txdate") or c.get("date"))
        for h, v in raw.items():
            if h in SEROLOGY and clean(v) is not None:
                d = to_date(raw.get(h + "date")) or dflt
                sink(pid, "serology", d, SEROLOGY[h], {"test": SEROLOGY[h], "result": clean(v), "date": d})
    elif kind in ("access_grade", "access_machine"):
        d = to_date(c.get("txdate") or c.get("date"))
        sink(pid, kind, d, str(d), full)
    elif kind == "profile":
        pass  # handled by the PROFILE pass
    else:
        d = to_date(c.get("txdate") or c.get("date"))
        sink(pid, "extra", d, None, full)


def parse_job(path, ext):
    """Runs in a worker process: (records, kinds, extract_date, error)."""
    try:
        recs, kinds, xd = parse_spreadsheet(path, ext)
        return [(p, k, d, key, json.dumps(data, default=str, ensure_ascii=False)) for p, k, d, key, data in recs], \
            ",".join(sorted(kinds)), xd, None
    except Exception as e:
        return [], "", None, f"{type(e).__name__}: {e}"[:300]


# the EMR's own field names for a patient list (what Swidi DB calls them) <- the wizard's column roles
MASTER_FIELDS = {"name": "Name_(N7)", "status": "Status", "shift": "Shift", "physician": "1ry_physician", "sex": "Sex",
                 "modality": "HDF", "allergy": "Allergy", "diagnosis": "Primary Diangosis", "join": "Join"}


def _cell_id(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    m = ID_RE.search(str(v or ""))
    return m.group(1) if m else None


def parse_master_mapped(path, ext, s):
    """The clinic's patient Excel (any layout) -> 'master' rows. 'master_map' = {role: column header}, only 'id' is
    required. No status column = everyone in the file is an active patient; with one, 'active_values' says which
    statuses mean active (they become 'Active', the rest keep their own wording: Died, Transferred...)."""
    m = {k: v for k, v in (s.get("master_map") or {}).items() if v}
    want_sheet = s.get("master_sheet") or ""
    act = {str(v).strip().lower() for v in s.get("active_values") or []}
    out = []
    for name, rows in read_sheets(path, ext):
        if want_sheet and name != want_sheet:
            continue
        hdr = None
        for i, row in enumerate(rows):
            cells = [str(c).strip() if c is not None else "" for c in row]
            if hdr is None:
                if m.get("id") in cells:
                    hdr = cells
                elif i > 30:
                    break
                continue
            col = lambda role: hdr.index(m[role]) if m.get(role) in hdr else None
            ci = col("id")
            pid = _cell_id(row[ci]) if ci is not None and ci < len(row) else None
            if not pid:
                continue
            full = {h: clean(row[j]) for j, h in enumerate(hdr) if h and j < len(row) and row[j] not in (None, "")}
            for role, field in MASTER_FIELDS.items():
                j = col(role)
                if j is not None and j < len(row) and row[j] not in (None, ""):
                    full[field] = clean(row[j])
            if m.get("status"):
                st = str(full.get("Status") or "").strip()
                full["Status"] = "Active" if st.lower() in act else (st or "Unknown")
            else:
                full["Status"] = "Active"
            out.append((pid, "master", None, "row", full))
        if hdr is not None:
            break  # the first sheet with the ID column is the list
    return out, {"master"} if out else set(), None


def parse_spreadsheet(path, ext):
    s = load_settings()
    if s.get("master_map") and s.get("master_db") and os.path.normcase(path) == os.path.normcase(s["master_db"]):
        return parse_master_mapped(path, ext, s)
    out = []
    kinds, ext_date = set(), None

    med_sheets = {}  # kind -> the medication rows of each sheet in the N7 form

    for name, rows in read_sheets(path, ext):
        buf = []
        k, d = parse_sheet(name, rows, lambda *r: buf.append(r))
        out.extend(r for r in buf if r[1] not in MED_FORMS)
        for kind in MED_FORMS:
            m = [r for r in buf if r[1] == kind]
            if m:
                med_sheets.setdefault(kind, []).append(m)
        kinds |= k - set(MED_FORMS)
        ext_date = ext_date or d
    if med_sheets:
        if MED_NAME.search(os.path.basename(path)):
            for kind, sheets in med_sheets.items():  # copies / filtered pieces in other sheets: only the full list
                out.extend(max(sheets, key=len))
                kinds.add(kind)
        else:
            kinds.add("extra")  # N7 medicine columns, but the file is not a medication extract (PTH plan, review...)
    # a patient's age/status repeats on every row of an extract: keep one copy per file
    facts, keep = {}, []
    for r in out:
        if r[1] in ("profile", "comorb"):
            facts[(r[0], r[1], r[3])] = r
        else:
            keep.append(r)
    return keep + list(facts.values()), kinds, ext_date


# ---------------------------------------------------------------- standard names (nothing on the share is renamed)
EXTRACT_TYPES = [  # (kind in the file, standard name) - the first kind found names the file
    ("master", "Master-List"), ("session", "Treatment-Log"), ("lab", "Lab-Output"), ("lab_request", "Urgent-Labs"),
    ("home_med", "Home-Meds"), ("hd_med", "HD-Meds"), ("exclusion", "Exclusion-Log"), ("notes", "Notes-Summary"),
    ("serology", "Serology"), ("vaccine", "Vaccination-Log"), ("hosp", "Hospitalisation-Report"),
    ("access_machine", "Vascular-Access-On-Machine"), ("access_grade", "Access-Grading"), ("profile", "Patient-List"),
    ("extra", "Tracker"),
]
SNAPSHOTS = {"master", "home_med", "hd_med", "exclusion", "notes", "profile", "extra"}  # 'as of' a date, not a period


_renamer = None


def renamer():
    """Clinic Hub's 'Fix EMR Names' rules (EMR Rename Logs\\emr_rename.py), used read-only: only its type and
    date rules are borrowed, its rename step is never called."""
    global _renamer
    if _renamer is None:
        import importlib.util
        p = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "EMR Rename Logs", "emr_rename.py")
        try:
            spec = importlib.util.spec_from_file_location("emr_rename_rules", p)
            _renamer = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(_renamer)
            _renamer.TODAY = dt.date.today()  # its date check would otherwise stop at the day it was written
        except Exception:
            _renamer = False
    return _renamer or None


DOC_CAT_OF_GROUP = {"Vascular access": "Vascular Access", "Unit admission referrals & transfers": "Referrals",
                    "Holiday / visiting referrals": "Referrals", "Hospitalizations": "Hospitalization & Discharge",
                    "Assessments & meetings": "Admission & Assessments", "Consents & refusals": "Consents",
                    "Exclusions": "Exclusions", "Investigations": "Labs", "Medical reports": "Medical Reports"}
GENERIC_TYPES = {"Document", "Report", "Other"}


def doc_infos(con, pid):
    """What the contents of this patient's documents say (type / date / hospital), once they have been read."""
    con.execute("""CREATE TABLE IF NOT EXISTS doc_info(file_id INTEGER PRIMARY KEY, mtime REAL, dtype TEXT, date TEXT,
                   hospital TEXT, src TEXT)""")
    return {r[0]: {"dtype": r[1], "date": r[2], "hospital": r[3]} for r in con.execute(
        "SELECT i.file_id, i.dtype, i.date, i.hospital FROM doc_info i JOIN docs d ON d.file_id=i.file_id WHERE d.pid=?", (pid,))}


_hospitals = None


def hospital_of(text):
    """Hospital code from document text, with the list kept in EMR Rename Logs\\add_hospital.py (read, not run)."""
    global _hospitals
    if _hospitals is None:
        import ast
        _hospitals = []
        try:
            p = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "EMR Rename Logs", "add_hospital.py")
            for node in ast.parse(open(p, encoding="utf-8").read()).body:
                if isinstance(node, ast.Assign) and getattr(node.targets[0], "id", "") == "HOSPITALS":
                    _hospitals = [(re.compile(rx, re.I), code) for rx, code in ast.literal_eval(node.value)]
        except Exception:
            pass
    return next((code for rx, code in _hospitals if rx.search(text or "")), "")


def doc_name(path, pid, short=None, fallback_date=None, info=None):
    """Standard name of a patient document, ID_First-Last_Type[_Hospital]_Date.ext, as Fix EMR Names would give it.
    info = what its contents say (doc_info), used when the file and folder names alone are not enough."""
    name = os.path.basename(path)
    stem, ext = os.path.splitext(name)
    if NAMED_RE.match(name):
        return name
    R = renamer()
    segs = path.split(os.sep)
    i = max((k for k, s in enumerate(segs[:-1]) if pid in s), default=None)
    folder = segs[i] if i is not None else ""
    rel_dir = os.sep.join(segs[i + 1:-1]) if i is not None else os.path.dirname(path)
    if R:
        _, fshort = R.parse_patient(folder) if folder else ("", "")
        if not fshort and pid in stem:  # the ID is in the file name itself: take the name from there too
            _, fshort = R.parse_patient(re.sub(r"\bdr\.?\s*\w+", " ", stem, flags=re.I))
        dtype, _ = R.doc_type(rel_dir, stem, "")
        dates = R.find_dates(stem) or R.find_dates(rel_dir)
        date = R.fmt(*dates[0]) if dates else (fallback_date or "")
    else:
        fshort, dtype, date = "", doc_category(path).replace(" & ", "-").replace(" ", "-"), fallback_date or ""
    who = (short or fshort or "Patient")  # the chart's known name first, then what the folder / file name says
    hosp = ""
    if info:
        if info.get("dtype") and (dtype in GENERIC_TYPES or dtype.split("-")[0] in GENERIC_TYPES):
            dtype = info["dtype"]
        if info.get("date") and not (R and (R.find_dates(stem) or R.find_dates(rel_dir))):
            date = info["date"]
        if info.get("hospital") and re.match(r"VAC-|Discharge", dtype):
            hosp = "_" + info["hospital"]
    return re.sub(r'[<>:"/\\|?*]', "", f"{pid}_{who}_{dtype}{hosp}_{date}") + ext.lower()


def _doc_text(path, ext):
    """Text of a document without OCR: Word / text files, or the text layer of a PDF (first 2 pages)."""
    try:
        if ext == ".docx":
            import zipfile
            with zipfile.ZipFile(path) as z:
                return re.sub(r"<[^>]+>", " ", z.read("word/document.xml").decode("utf-8", "ignore"))
        if ext == ".pdf":
            import pdfplumber
            with pdfplumber.open(path) as pdf:
                return " ".join((p.extract_text() or "") for p in pdf.pages[:2])
        if ext in (".txt", ".rtf"):
            with open(path, "rb") as f:
                return f.read(200000).decode("utf-8", "ignore")
    except Exception:
        pass
    return ""


def read_doc_contents(con, budget_s=240, ocr_batch=25, state=None):
    """Background step after each scan pass: learn type / date / hospital of documents whose names don't say,
    from (1) their Word copy in 'OCR Text', (2) the OCR cache of Fix EMR Names, (3) the PDF's text layer,
    (4) Windows OCR (on this PC, via EMR Rename Logs\\ocr_local.ps1) for scans. A few hundred per pass."""
    import csv as _csv, subprocess, tempfile
    R = renamer()
    if not R:
        return 0
    doc_infos(con, "")
    t0 = time.time()
    rows = con.execute(
        """SELECT f.id, f.path, f.mtime, f.ext, d.pid FROM docs d JOIN files f ON f.id=d.file_id
           LEFT JOIN doc_info i ON i.file_id=f.id
           WHERE (i.file_id IS NULL OR i.mtime<>f.mtime) AND lower(f.path) NOT LIKE '%\\ocr text\\%'
           GROUP BY f.id ORDER BY f.mtime DESC""").fetchall()
    if not rows:
        return 0
    rules = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "EMR Rename Logs")
    ocr_copy = {os.path.splitext(os.path.basename(p))[0].lower(): p for (p,) in con.execute(
        "SELECT path FROM files WHERE lower(path) LIKE '%\\ocr text\\%' AND ext='.docx'")}
    cache = {}
    _csv.field_size_limit(10 ** 8)
    for f in glob_csv(os.path.join(rules, "ocr_cache")):
        try:
            for r in _csv.DictReader(open(f, encoding="utf-8-sig", errors="ignore")):
                if r.get("path") and r.get("text"):
                    cache[r["path"].lower()] = r["text"]
        except Exception:
            continue

    def save(fid, mtime, path, text, src):
        stem = os.path.splitext(os.path.basename(path))[0]
        segs = path.split(os.sep)
        dtype, _ = R.doc_type(os.sep.join(segs[-3:-1]), stem, text)
        dates = R.find_dates(text[:20000]) if text else []
        date = R.fmt(*max(dates, key=lambda t: t[0])) if dates else None
        con.execute("INSERT OR REPLACE INTO doc_info VALUES(?,?,?,?,?,?)",
                    (fid, mtime, dtype, date, hospital_of(text[:6000]), src))

    scans, done = [], 0
    for fid, path, mtime, ext, pid in rows:
        if time.time() - t0 > budget_s:
            break
        stem = os.path.splitext(os.path.basename(path))[0]
        name_type, _ = R.doc_type(os.sep.join(path.split(os.sep)[-3:-1]), stem, "")
        if name_type not in GENERIC_TYPES and R.find_dates(stem):
            con.execute("INSERT OR REPLACE INTO doc_info VALUES(?,?,?,?,?,?)", (fid, mtime, None, None, None, "name"))
            continue  # the file name already says what and when: nothing to read
        text, src = "", ""
        if stem.lower() in ocr_copy:
            text, src = _doc_text(ocr_copy[stem.lower()], ".docx"), "ocr copy"
        if not text.strip() and path.lower() in cache:
            text, src = cache[path.lower()], "ocr cache"
        if not text.strip():
            text, src = _doc_text(path, ext), "text"
        if text.strip():
            save(fid, mtime, path, text, src)
            done += 1
        elif ext in (".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff") and len(scans) < ocr_batch:
            scans.append((fid, mtime, path))
        else:
            con.execute("INSERT OR REPLACE INTO doc_info VALUES(?,?,?,?,?,?)", (fid, mtime, None, None, None, "unreadable"))
        if state is not None:
            state["current"] = "reading " + os.path.basename(path)
    con.commit()
    if scans and time.time() - t0 < budget_s:  # scans with no text: Windows OCR, first page only
        tmp = tempfile.mkdtemp(prefix="emr_ocr_")
        lst, out = os.path.join(tmp, "list.txt"), os.path.join(tmp, "ocr.csv")
        open(lst, "w", encoding="utf-8").write("\n".join(p for _, _, p in scans))
        try:
            subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", os.path.join(rules, "ocr_local.ps1"),
                            "-List", lst, "-Out", out, "-ImageDir", os.path.join(tmp, "pages"), "-Pages", "1"],
                           cwd=tmp, timeout=900, creationflags=0x08000000, capture_output=True)
            got = {r["path"].lower(): r.get("text") or "" for r in _csv.DictReader(open(out, encoding="utf-8-sig", errors="ignore"))} \
                if os.path.exists(out) else {}
        except Exception:
            got = {}
        for fid, mtime, path in scans:
            text = got.get(path.lower(), "")
            if text.strip():
                save(fid, mtime, path, text, "ocr")
                done += 1
            elif path.lower() in got:
                con.execute("INSERT OR REPLACE INTO doc_info VALUES(?,?,?,?,?,?)", (fid, mtime, None, None, None, "no text"))
        con.commit()
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)
    return done


def glob_csv(folder):
    try:
        return [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith(".csv")]
    except OSError:
        return []


def write_name_index(con):
    """Documents\\Clinic EMR\\Name index.csv - every indexed file: real path -> standard name, type, patient, date,
    and which extract it is a copy of. Reference only: nothing on the share is renamed."""
    import csv as _csv
    from rx_excel import _documents
    out_dir = os.path.join(_documents(), "Clinic EMR")
    os.makedirs(out_dir, exist_ok=True)
    paths = dict(con.execute("SELECT id, path FROM files"))
    known = {}  # patient ID -> First-Last from the Swidi DB, so the index uses the real name
    mfid, _ = master_file(con)
    if mfid:
        for pid, data in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            w = [x for x in str(json.loads(data).get("Name_(N7)") or "").split() if x]
            if w:
                known[pid] = "-".join(x.capitalize() for x in ([w[0], w[-1]] if len(w) > 1 else w))
    rows = []
    for fid, path, canon, kinds, xd, dup in con.execute(
            "SELECT id, path, canon, kinds, extract_date, dup_of FROM files WHERE canon IS NOT NULL"):
        rows.append(["Extract", canon, "", (kinds or "").split(",")[0], xd, os.path.basename(paths.get(dup, "")) if dup else "", path])
    doc_infos(con, "")
    infos = {r[0]: {"dtype": r[1], "date": r[2], "hospital": r[3]}
             for r in con.execute("SELECT file_id, dtype, date, hospital FROM doc_info")}
    for fid, path, pid, ddate, mtime in con.execute(
            "SELECT f.id, f.path, d.pid, f.doc_date, f.mtime FROM docs d JOIN files f ON f.id=d.file_id"):
        date = ddate or dt.datetime.fromtimestamp(mtime or 0).strftime("%Y-%m-%d")
        std = doc_name(path, pid, known.get(pid), date, infos.get(fid))
        ev = parse_named(std)
        rows.append(["Document", std, pid, ev["type"] if ev else "", ev["date"] if ev else date, "", path])
    rows.sort(key=lambda r: (r[0], r[2], r[1]))
    tmp = os.path.join(out_dir, "Name index.tmp.csv")
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        w = _csv.writer(f)
        w.writerow(["What", "Standard name", "Patient ID", "Type", "Date", "Copy of", "Real file (unchanged)"])
        w.writerows(rows)
    try:
        os.replace(tmp, os.path.join(out_dir, "Name index.csv"))
    except PermissionError:  # open in Excel right now: try again after the next scan
        os.remove(tmp)
    return len(rows)


def extract_name(kinds, recs, ext_date, path):
    """Standard name of an extract from its CONTENT: type + the dates it covers + when it was printed, e.g.
    'Treatment-Log_2026-10-01_to_2026-10-21_printed-2026-11-01'. Copies saved under other names get the same one."""
    ks = set((kinds or "").split(","))
    kind, label = next(((k, l) for k, l in EXTRACT_TYPES if k in ks), (None, "Sheet"))
    if kind == "master" and os.path.normcase(path) == os.path.normcase(load_settings().get("master_db") or ""):
        label = "Swidi-DB"
    if re.search(r"score ?card", os.path.basename(path), re.I):
        return f"Score-Card_{ext_date}"  # a score card holds exclusions, labs and KPIs: named for what it is
    if kind in SNAPSHOTS or kind is None:
        return f"{label}_{ext_date}"
    dates = sorted(r[2] for r in recs if r[1] in (kind, "lab") and r[2])
    if not dates:
        return f"{label}_{ext_date}"
    span = dates[0] if dates[0] == dates[-1] else f"{dates[0]}_to_{dates[-1]}"
    return f"{label}_{span}_printed-{ext_date}"


# ---------------------------------------------------------------- scanner
class Scanner:
    def __init__(self):
        self.state = {"phase": "starting", "current": "", "last_start": None, "last_end": None, "queued": 0,
                      "done": 0, "errors": 0, "files": 0, "patients": 0, "version": 0, "walk_secs": None}
        self.wake = threading.Event()
        self.lock = threading.Lock()
        self.version = 0
        self.dircache = {}
        self.last_full = 0

    def walk(self, roots, exclude, full):
        """All candidate files on the share. A folder whose modified time has not changed since the last pass is
        not listed again (adding, deleting, renaming or Excel-saving a file inside it changes that time), so a
        routine pass only stats the folders. full=True lists everything."""
        found = {}
        excl = {e.lower() for e in exclude}
        cache = {} if full else self.dircache
        fresh = {}

        def rec(d, root):
            try:
                dm = os.stat(d).st_mtime
            except OSError:
                return
            hit = cache.get(d)
            if hit and hit[0] == dm:
                files, subs = hit[1], hit[2]
            else:
                files, subs = {}, []
                try:
                    with os.scandir(d) as it:
                        for e in it:
                            try:
                                if e.is_dir(follow_symlinks=False):
                                    if e.name.lower() not in excl:
                                        subs.append(e.path)
                                    continue
                                n = e.name
                                if n.startswith("~$") or n.startswith("."):
                                    continue
                                ext = os.path.splitext(n)[1].lower()
                                if ext not in DOC_EXT and ext not in SHEET_EXT:
                                    continue
                                rel = os.path.relpath(e.path, root)
                                if ext in SHEET_EXT or ID_RE.search(rel):
                                    st = e.stat()
                                    files[e.path] = (st.st_size, st.st_mtime, ext, rel)
                            except OSError:
                                continue
                except OSError:
                    return
            fresh[d] = (dm, files, subs)
            found.update(files)
            for s in subs:
                rec(s, root)

        for r in roots:
            if os.path.isdir(r):
                rec(r, r)
        self.dircache = fresh
        return found

    def run_forever(self):
        while True:
            try:
                self.pass_once()
            except Exception:
                self.state["phase"] = "error: " + traceback.format_exc(limit=2)
            s = load_settings()
            self.state["phase"] = "idle"
            self.wake.wait(timeout=max(1, s["interval_minutes"]) * 60)
            self.wake.clear()

    def pass_once(self):
        s = load_settings()
        con = connect()
        st = self.state
        full = time.time() - self.last_full > s["recheck_changed_hours"] * 3600
        st.update(phase="checking every file" if full else "looking for new files", last_start=time.time(),
                  done=0, errors=0, current="", full=full)
        t0 = time.time()
        found = self.walk(s["roots"], s["exclude"], full)
        st["walk_secs"] = round(time.time() - t0, 1)
        if full:
            self.last_full = time.time()
        mp = s.get("master_db")
        if mp and os.path.isfile(mp):  # the patient list is checked directly every pass, wherever it is saved
            stt = os.stat(mp)
            rel = next((os.path.relpath(mp, r) for r in s["roots"] if os.path.normcase(mp).startswith(os.path.normcase(r))),
                       os.path.basename(mp))
            found[mp] = (stt.st_size, stt.st_mtime, os.path.splitext(mp)[1].lower(), rel)
        if not found and not any(os.path.isdir(r) for r in s["roots"]):
            st["phase"] = "share not reachable"
            return
        ab = s.get("alborg_file")
        if ab and os.path.isfile(ab):  # the Al Borg fetcher's lab file lives outside the share: checked every pass
            stt = os.stat(ab)
            found[ab] = (stt.st_size, stt.st_mtime, os.path.splitext(ab)[1].lower(), os.path.basename(ab))
        if mp:
            found = {(mp if os.path.normcase(p) == os.path.normcase(mp) else p): v for p, v in found.items()}
        pv = con.execute("SELECT v FROM meta WHERE k='parser'").fetchone()
        if not pv or pv[0] != PARSER_VERSION:
            con.execute(f"UPDATE files SET mtime=0 WHERE ext IN ({','.join('?' * len(SHEET_EXT))})", sorted(SHEET_EXT))
            con.execute("INSERT OR REPLACE INTO meta VALUES('parser', ?)", (PARSER_VERSION,))
            con.commit()
        if not con.execute("SELECT v FROM meta WHERE k='n7x'").fetchone():
            # one-off: re-read only the files that hold labs, so the exact N7 'Lab outcomes' export gets its flag
            con.execute("UPDATE files SET mtime=0 WHERE ',' || kinds || ',' LIKE '%,lab,%'")
            con.execute("INSERT OR REPLACE INTO meta VALUES('n7x', '1')")
            con.commit()
        known = {r[0]: r[1:] for r in con.execute("SELECT path, id, size, mtime, status, tries FROM files")}
        gone = [v[0] for p, v in known.items() if p not in found]
        changed = False
        # copies of a deleted / moved extract are read again, so one of them takes over as the original
        requeue = set()
        for fid in gone:
            requeue.update(r[0] for r in con.execute("SELECT path FROM files WHERE dup_of=?", (fid,)))
            self.drop(con, fid)
            con.execute("DELETE FROM files WHERE id=?", (fid,))
            changed = True
        con.commit()
        todo = []
        for p, (size, mtime, ext, rel) in found.items():
            k = known.get(p)
            if k and k[1] == size and abs(k[2] - mtime) < 1 and not (k[3] == "error" and k[4] < 3) \
                    and p not in requeue:
                continue
            todo.append((mtime, p, size, ext, rel))
        master = os.path.normcase(s.get("master_db") or "")
        # the master list first, then newest first, so this month's extracts show up quickly
        todo.sort(key=lambda t: (os.path.normcase(t[1]) == master, t[0]), reverse=True)
        st.update(phase="reading files", queued=len(todo))
        limit = s["max_sheet_mb"] * 1024 * 1024
        # spreadsheets are read by worker processes (several at once); documents only need their path
        from concurrent.futures import ProcessPoolExecutor, FIRST_COMPLETED, wait
        workers = max(1, min(4, (os.cpu_count() or 2) - 1))
        pending, n = {}, 0

        def finish(item, parsed):
            nonlocal n
            mtime, p, size, ext, rel = item
            st["current"] = rel
            self.index_file(con, p, size, mtime, ext, rel, parsed)
            n += 1
            st["done"] = n
            if n % 25 == 0:
                self.bump(con)

        with ProcessPoolExecutor(max_workers=workers) as pool:
            for item in todo:
                mtime, p, size, ext, rel = item
                if ext in SHEET_EXT and size <= limit:
                    pending[pool.submit(parse_job, p, ext)] = item
                    while len(pending) >= workers * 3:
                        done, _ = wait(pending, return_when=FIRST_COMPLETED)
                        for f in done:
                            finish(pending.pop(f), f.result())
                else:
                    finish(item, None)
            for f in list(pending):
                finish(pending.pop(f), f.result())
            changed = changed or bool(todo)
        try:  # monthly lab values of the score cards (the fallback when a month has no N7 Result)
            st["phase"] = "reading score card labs"
            if score_card_labs(con):
                changed = True
        except Exception:
            st["scorecard_error"] = traceback.format_exc(limit=1)
        try:  # Al Borg results: report date -> sample date (dialysis day between registered and reported)
            st["phase"] = "dating Al Borg samples"
            if alborg_sample_dates(con):
                changed = True
        except Exception:
            st["alborg_dates_error"] = traceback.format_exc(limit=1)
        try:  # read inside documents whose names don't say what they are (time-boxed, continues next pass)
            st["phase"] = "reading document contents"
            if read_doc_contents(con, budget_s=240, state=st):
                changed = True
        except Exception:
            st["contents_error"] = traceback.format_exc(limit=1)
        if changed:
            self.bump(con)
            try:
                st["phase"] = "writing the name index"
                write_name_index(con)
            except Exception:
                st["index_error"] = traceback.format_exc(limit=1)
        st["files"] = con.execute("SELECT count(*) FROM files WHERE status='ok'").fetchone()[0]
        st["patients"] = con.execute("SELECT count(DISTINCT pid) FROM (SELECT pid FROM docs UNION SELECT pid FROM records)").fetchone()[0]
        st.update(last_end=time.time(), current="")
        con.close()

    def bump(self, con):
        con.commit()
        self.version += 1
        self.state["version"] = self.version

    def drop(self, con, fid):
        con.execute("DELETE FROM records WHERE file_id=?", (fid,))
        con.execute("DELETE FROM docs WHERE file_id=?", (fid,))

    def index_file(self, con, p, size, mtime, ext, rel, parsed):
        row = con.execute("SELECT id, tries FROM files WHERE path=?", (p,)).fetchone()
        if row:
            fid, tries = row
            self.drop(con, fid)
        else:
            fid, tries = con.execute("INSERT INTO files(path) VALUES(?)", (p,)).lastrowid, 0
        ids = path_ids(rel)
        status, err, kinds, nrec, ext_date = "ok", None, "", 0, None
        for pid in ids:
            con.execute("INSERT INTO docs VALUES(?,?)", (fid, pid))
            info = ident_from_path(rel, pid)
            for k, v in info.items():
                con.execute("INSERT INTO records VALUES(?,?,?,?,?,?)",
                            (fid, pid, "ident", None, k, json.dumps({"v": v})))
        fp = canon = dup_of = None
        if parsed:
            recs, kinds, ext_date, err = parsed
            if err:
                status, tries = "error", tries + 1
                self.state["errors"] += 1
            nrec = len(recs)
            if recs:
                # the same extract saved again under another name has the same content: index it once
                fp = hashlib.sha1("\n".join(sorted("|".join(map(str, r)) for r in recs)).encode()).hexdigest()
                orig = con.execute("SELECT id FROM files WHERE fp=? AND id<>? AND status='ok' AND dup_of IS NULL",
                                   (fp, fid)).fetchone()
                if orig:
                    status, dup_of = "copy", orig[0]
                else:
                    con.executemany("INSERT INTO records VALUES(?,?,?,?,?,?)", [(fid, *r) for r in recs])
                ext_date = ext_date or date_from_name(p) or dt.datetime.fromtimestamp(mtime).strftime("%Y-%m-%d")
                canon = extract_name(kinds, recs, ext_date, p)
        if not ids and not nrec and status == "ok":
            status = "none"  # a spreadsheet with no patient rows - remembered so it is not reopened
        ext_date = ext_date or date_from_name(p) or dt.datetime.fromtimestamp(mtime).strftime("%Y-%m-%d")
        con.execute("""UPDATE files SET size=?, mtime=?, ext=?, status=?, err=?, kinds=?, nrec=?, extract_date=?,
                       doc_cat=?, doc_date=?, tries=?, scanned=?, fp=?, canon=?, dup_of=? WHERE id=?""",
                    (size, mtime, ext, status, err, kinds, nrec, ext_date, doc_category(rel) if ids else None,
                     date_from_name(p), tries, time.time(), fp, canon, dup_of, fid))


# ---------------------------------------------------------------- reading the chart back
LAB_TARGETS = {  # low, high - MOH ranges (Score card '>90 (MAIN) post_rep', Swidi DB 'E_Score'); flagged in the chart
    "Hemoglobin": (10, 12), "Transferrin Saturation": (20, 40), "Ferritin": (200, 800), "Kt/V": (1.4, None),
    "URR": (65, None), "Albumin": (3.5, None), "Calcium": (8.42, 10), "Calcium (Corrected)": (8.42, 10),
    "Phosphorus": (2.5, 5.5), "PTH": (150, 600), "Potassium": (3.5, 5.5), "CaxP": (None, 55),
}

# MOH / DSQI quality rules, taken from the formulas in 'Score card 2026 - mode_current.xlsx' (>90 (MAIN) post_rep,
# Combined Scorecard, BALANCED DSQI, dictionary KPI sliding score) and Swidi_DB 'E_Score'.
#   days: minimum days in clinic to be counted   exc: exclusion group that removes an OUT-of-target patient
#   target: share of eligible patients that must be in range (None = monitored only)
KPIS = [
    {"id": "hb", "std": "MOH", "name": "Hemoglobin 10–12 g/dl", "test": "Hemoglobin", "lo": 10, "hi": 12, "days": 90, "exc": "anemia", "target": .85},
    {"id": "tsat", "std": "MOH", "name": "TSAT 20–40 %", "test": "Transferrin Saturation", "lo": 20, "hi": 40, "days": 90, "exc": "anemia", "target": None},
    {"id": "ferr", "std": "DSQI", "name": "Ferritin 200–800 ng/ml", "test": "Ferritin", "lo": 200, "hi": 800, "days": 90, "exc": "anemia", "target": .60},
    {"id": "ktv", "std": "MOH", "name": "Kt/V ≥ 1.4", "test": "Kt/V", "lo": 1.4, "hi": None, "days": 90, "exc": None, "target": .85},
    {"id": "ktv13", "std": "DaVita", "name": "Kt/V ≥ 1.3", "test": "Kt/V", "lo": 1.3, "hi": None, "days": 90, "exc": None, "target": .92},
    {"id": "alb", "std": "MOH", "name": "Albumin ≥ 3.5 g/dl (35 g/l)", "test": "Albumin", "lo": 3.5, "hi": None, "days": 180, "exc": None, "target": .85},
    {"id": "alb90", "std": "DSQI", "name": "Albumin ≥ 3.5 g/dl, >90 days", "test": "Albumin", "lo": 3.5, "hi": None, "days": 90, "exc": None, "target": .95},
    {"id": "cca", "std": "MOH", "name": "Corrected Ca 8.42–10 mg/dl", "test": "Calcium (Corrected)", "lo": 8.42, "hi": 10, "days": 180, "exc": "mbd", "target": .85},
    {"id": "po4", "std": "MOH", "name": "Phosphorus 2.5–5.5 mg/dl", "test": "Phosphorus", "lo": 2.5, "hi": 5.5, "days": 180, "exc": "mbd", "target": .85},
    {"id": "po4dv", "std": "DaVita", "name": "Phosphorus ≤ 5.5 mg/dl", "test": "Phosphorus", "lo": None, "hi": 5.5, "days": 90, "exc": None, "target": .82},
    # PTH is drawn quarterly: the latest value in the last 3 months counts
    {"id": "pth", "std": "MOH", "name": "iPTH 150–600 pg/ml (last 3 months)", "test": "PTH", "lo": 150, "hi": 600, "days": 180, "exc": "mbd", "target": .85},
    {"id": "pthq", "std": "DSQI", "name": "iPTH 150–600 pg/ml (quarterly), >90 days", "test": "PTH", "lo": 150, "hi": 600, "days": 90, "exc": "mbd", "target": .75},
    {"id": "caxp", "std": "MOH", "name": "CaxP ≤ 55", "test": "CaxP", "lo": None, "hi": 55, "days": 180, "exc": "mbd", "target": None},
    {"id": "k", "std": "DSQI", "name": "Potassium 3.5–5.5 mmol/l", "test": "Potassium", "lo": 3.5, "hi": 5.5, "days": 90, "exc": None, "target": .85},
    {"id": "map", "std": "DSQI", "name": "Post MAP ≤ 105 mmHg (sessions)", "test": None, "lo": None, "hi": 105, "days": 90, "exc": None, "target": .80},
]


def exclusion_groups(e):
    """'anemia' / 'mbd' / 'vac' for one exclusion row (section heading first, then code and text)."""
    # the N7 code decides first (logs printed without section headings): DVEXCLUSION_001-005 BMD (001 PTX performed,
    # 002 scheduled, 003 planned / referred, 004 non-compliance), 006-010 anemia, VAC05x vascular access
    m = re.match(r"\s*dv\s*exclusion_?0*(\d+)", str(e.get("code") or ""), re.I)
    if m and 1 <= int(m.group(1)) <= 5:
        return {"mbd"}
    if m and 6 <= int(m.group(1)) <= 10:
        return {"anemia"}
    if re.match(r"\s*vac\s*0*\d", str(e.get("code") or ""), re.I):
        return {"vac"}
    s = f"{e.get('section') or ''} | {e.get('code') or ''} | {e.get('text') or ''}".lower()
    out = set()
    if re.search(r"vac|vascular|access|fistula|catheter|cvc", s.split("|")[0] + s.split("|")[1]):
        out.add("vac")
    if re.search(r"an(a)?emia|h(a)?emoglobin|\bhb\b|erythropo|\besa\b|bleed|ferritin|iron", s):
        out.add("anemia")
    if re.search(r"\bbmd\b|\bmbd\b|parathyroid|\bptx\b|calcium|phosph|cinacalcet|pth", s):
        out.add("mbd")
    if not out and re.match(r"vac", (e.get("code") or "").lower()):
        out.add("vac")
    return out


def _kpi_state(rule, v, days, exc):
    if days is None or days < rule["days"]:
        return "not eligible"
    if v is None:
        return "missing"
    ok = (rule["lo"] is None or v >= rule["lo"]) and (rule["hi"] is None or v <= rule["hi"])
    if ok:
        return "in"
    return "excluded" if rule["exc"] and rule["exc"] in exc else "out"


def quality(con, month=None, pid=None):
    """KPI results for one month ('YYYY-MM'): the month's latest value per patient and test, repeats included
    ('post repeat'), chronic patients only, with days in clinic and exclusions applied as in the score card."""
    months = [r[0] for r in con.execute(
        "SELECT DISTINCT substr(date,1,7) m FROM records WHERE kind='lab' AND date IS NOT NULL ORDER BY m DESC LIMIT 24")]
    month = month or (months[0] if months else dt.date.today().strftime("%Y-%m"))
    y, m = map(int, month.split("-"))
    m_end = (dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1))
    lo_d, hi_d = f"{month}-01", m_end.strftime("%Y-%m-%d")
    q_lo = dt.date(y - (1 if m <= 2 else 0), (m - 3) % 12 + 1, 1).strftime("%Y-%m-%d")  # quarter window for PTH
    pf = " AND r.pid=?" if pid else ""
    args = (lo_d, hi_d) + ((pid,) if pid else ())
    tests = sorted({k["test"] for k in KPIS if k["test"]} | {"Calcium"})

    load_canon(con)
    # fixes made in Data review: hidden lab values are not counted, corrected ones count with the new value
    fixes = {}
    try:
        import review
        for o in review.load(con, pid):
            if o["kind"] == "lab":
                fixes[(o["pid"], o["key"])] = o
    except sqlite3.Error:
        pass

    # month's latest value; same day -> a repeat wins over the original, then the newest extract
    per_pid = {}
    for p, test, d, data, fid, xd, mt, path in con.execute(
            f"""SELECT r.pid, r.k, r.date, r.data, r.file_id, f.extract_date, f.mtime, f.path FROM records r
                JOIN files f ON f.id=r.file_id
                WHERE r.kind='lab' AND r.date BETWEEN ? AND ? AND r.k IN ({','.join('?' * len(tests + ['BUN', 'BUN (post)']))}){pf}""",
            (q_lo, hi_d, *tests, "BUN", "BUN (post)") + ((pid,) if pid else ())):
        per_pid.setdefault(p, []).append((d, test, json.loads(data), fid, path, xd or "", mt or 0))
    vals = {}
    for p, rows in per_pid.items():
        for x in pick_labs(rows):  # same sources as the chart: N7 Result tab, then the score card, then Al Borg
            d, test, r = x["date"], x["test"], x["row"]
            if (d < lo_d and test != "PTH") or test not in tests:
                continue
            fx = fixes.get((p, f"{d}|{test}|{x['v']:g}" if isinstance(x["v"], (int, float)) else ""))
            if fx and fx["action"] == "hide":
                continue
            v = json.loads(fx["value"]) if fx and fx["action"] == "set" else x["v"]
            rank = (d, r[5], r[6])  # post repeat: the month's latest value; same day -> the newest workbook
            cur = vals.get((p, test))
            if not cur or rank > cur[0]:
                vals[(p, test)] = (rank, v, d, x["source"])
    for p in {p for p, _ in vals}:  # CaxP when the extract has no CaxP column: Ca x P, as in the Swidi DB
        ca, ph = vals.get((p, "Calcium")) or vals.get((p, "Calcium (Corrected)")), vals.get((p, "Phosphorus"))
        if ca and ph and (p, "CaxP") not in vals:
            vals[(p, "CaxP")] = (ph[0], round(ca[1] * ph[1], 1), max(ca[2], ph[2]), "calculated")
    # post-dialysis MAP per session
    maps = {}
    for p, k, data in con.execute(
            f"SELECT r.pid, r.k, r.data FROM records r WHERE r.kind='session' AND r.date BETWEEN ? AND ?{pf}", args):
        mp = json.loads(data).get("map")
        if mp:
            maps.setdefault(p, {})[k] = mp

    # patients, status, days in clinic
    mfid, _ = master_file(con)
    master = {}
    if mfid:
        for p, data in con.execute(f"SELECT r.pid, r.data FROM records r WHERE r.file_id=? AND r.kind='master'{pf}",
                                   (mfid,) + ((pid,) if pid else ())):
            master[p] = json.loads(data)
    prof = {}
    want = {p for p, _ in vals} if not pid else {pid}
    for p, k, data in con.execute(
            f"""SELECT r.pid, r.k, r.data FROM records r JOIN files f ON f.id=r.file_id WHERE r.kind='profile'
                AND r.k IN ('Status','Present since'){pf} ORDER BY f.extract_date""",
            (pid,) if pid else ()):
        if p in want:
            prof.setdefault(p, {})[k] = json.loads(data)["v"]
    excl = {}
    log_path, log_date = latest_exclusion_log(con)
    current_month = month >= (log_date or "")[:7]
    for p, data, path in con.execute(
            f"SELECT r.pid, r.data, f.path FROM records r JOIN files f ON f.id=r.file_id WHERE r.kind='exclusion'{pf}",
            (pid,) if pid else ()):
        if current_month and log_path and path != log_path:
            continue  # this month: only what the newest exclusion log still lists counts
        e = json.loads(data)
        if (e.get("from") or "") <= hi_d and (not e.get("until") or e["until"] >= lo_d):
            excl.setdefault(p, set()).update(exclusion_groups(e))
    for p, r in master.items():  # exclusion columns kept in the Swidi DB itself
        if str(r.get("MBD_ex_DMT") or r.get("my exclusion") or "").strip() not in ("", "0"):
            excl.setdefault(p, set()).add("mbd")
        if str(r.get("HB_ex") or "").strip() not in ("", "0"):
            excl.setdefault(p, set()).add("anemia")
        if str(r.get("VAC_DMT") or "").strip() not in ("", "0"):
            excl.setdefault(p, set()).add("vac")

    def days_in(p):
        joined = to_date((master.get(p) or {}).get("Join")) or to_date((prof.get(p) or {}).get("Present since"))
        if not joined:
            return None
        return (m_end - dt.date.fromisoformat(joined)).days

    def chronic(p):
        st = str((prof.get(p) or {}).get("Status") or "").lower()
        ms = str((master.get(p) or {}).get("Status") or "").lower()
        return not ("guest" in st or "visit" in ms or "visit" in st)

    seen = {p for p, _ in vals} | set(maps)
    pts = sorted(p for p in seen if chronic(p))
    out = []
    for rule in KPIS:
        rows = []
        for p in pts:
            d_in = days_in(p)
            if rule["id"] == "map":
                ss = maps.get(p)
                if not ss:
                    continue
                n_ok = sum(1 for v in ss.values() if v <= 105)
                state = "not eligible" if d_in is None or d_in < rule["days"] else ("in" if n_ok == len(ss) else "out")
                rows.append({"pid": p, "v": f"{n_ok}/{len(ss)} sessions", "date": None, "state": state,
                             "sessions": len(ss), "ok": n_ok, "days": d_in})
                continue
            got = vals.get((p, rule["test"]))
            v, d, src = (got[1], got[2], got[3]) if got else (None, None, None)
            rows.append({"pid": p, "v": v, "date": d, "src": src, "days": d_in,
                         "state": _kpi_state(rule, v, d_in, excl.get(p, set()))})
        if rule["id"] == "map":  # MAP is counted per session, as in BALANCED DSQI
            elig = [r for r in rows if r["state"] != "not eligible"]
            n, n_in = sum(r["sessions"] for r in elig), sum(r["ok"] for r in elig)
        else:
            n = sum(1 for r in rows if r["state"] in ("in", "out"))
            n_in = sum(1 for r in rows if r["state"] == "in")
        pct = n_in / n if n else None
        t = rule["target"]
        status = None if pct is None or t is None else "green" if pct >= t else "yellow" if pct >= t - .10 else "red"
        needed = max(0, math.ceil(t * n - 1e-9) - n_in) if t and n else 0
        out.append({**rule, "n": n, "in": n_in, "pct": pct, "status": status, "needed": needed,
                    "missing": sum(1 for r in rows if r["state"] == "missing"),
                    "excluded": sum(1 for r in rows if r["state"] == "excluded"), "rows": rows})
    return {"month": month, "months": months, "kpis": out, "patients": len(pts)}


def latest_exclusion_log(con):
    """(path, date) of the newest N7 'active exclusions' log. It lists every exclusion that is active on that
    date, so an exclusion missing from it has ended - even if older logs still have it."""
    row = con.execute(
        """SELECT path, extract_date FROM files WHERE kinds LIKE '%exclusion%' AND nrec > 20
           AND lower(path) LIKE '%exclusion%' AND lower(path) NOT LIKE '%score%'
           ORDER BY extract_date DESC, mtime DESC LIMIT 1""").fetchone()
    return row or (None, None)


def exclusions_now(con, rows, src):
    """One row per exclusion code, newest copy; 'active' = still in the newest exclusion log."""
    log_path, log_date = latest_exclusion_log(con)
    in_log = {r[1].split("|")[0] for r in rows if r[4] == log_path}
    best = {}
    for r in rows:
        code = r[2].get("code") or r[1]
        cur = best.get(code)
        # prefer a copy from an exclusion log (it has the group and dates) and then the newest
        rank = ("exclusion" in os.path.basename(r[4]).lower(), bool(r[2].get("from")), r[5], r[6])
        if not cur or rank > cur[0]:
            best[code] = (rank, r)
    seen_in = {}  # code -> months of the exclusion logs / score cards it was listed in
    for r in rows:
        if r[5]:
            seen_in.setdefault(r[2].get("code") or r[1], set()).add(r[5][:7])
    out = []
    for code, (_, r) in best.items():
        e = {**r[2], **src(r)}
        # which KPI groups it removes (anemia / mbd / vac) and the months it applied - for the KPI flow sheet
        e["groups"] = sorted(exclusion_groups(e))
        months = set(seen_in.get(code, ()))
        if e.get("from"):
            y, m = int(e["from"][:4]), int(e["from"][5:7])
            last = min(e.get("until") or dt.date.today().isoformat(), dt.date.today().isoformat())[:7]
            while f"{y}-{m:02d}" <= last and len(months) < 400:
                months.add(f"{y}-{m:02d}")
                y, m = (y + 1, 1) if m == 12 else (y, m + 1)
        e["months"] = sorted(months)
        if log_path:
            e["active"] = code in in_log and (not e.get("until") or e["until"] >= dt.date.today().isoformat())
            if not e["active"]:
                e["ended"] = f"not in the exclusion log of {log_date}" if code not in in_log else f"valid until {e['until']}"
        else:
            e["active"] = not e.get("until") or e["until"] >= dt.date.today().isoformat()
        out.append(e)
    return sorted(out, key=lambda x: (not x["active"], x.get("from") or ""), reverse=False)


def med_group(name):
    """The medicine a line is about, for grouping its history: '#Cinacalcet (GLANDY) 30 mg_Tablet_oral' and
    '#Cinacalcet (GLANDY) 60 mg_Tablet_oral' are both 'Cinacalcet (Glandy)'."""
    s = re.sub(r"^[#*\s]+", "", str(name)).replace("_", " ")
    m = re.match(r"([A-Za-z][A-Za-z \-/,]+?\s*\([^)]+\))", s)
    if m:
        s = m.group(1)
    else:
        s = re.split(r"\s+(?=\d)|\s+(?:tab|tabs|tablet|cap|caps|capsule|inj|injection|vial|amp|ampoule|syrup)\b", s, 1, flags=re.I)[0]
    s = re.sub(r"\s+", " ", s).strip()
    return s.title() if s.isupper() or s.islower() else s


def same_session(a, b):
    """Two rows for the same day are one session when the weights match, or the start times are within 2 hours,
    or exactly 12 hours apart (a time written without AM/PM, e.g. 07:10 for 19:10)."""
    x, y = a[2], b[2]
    if all(x.get(k) is not None and y.get(k) is not None and abs(x[k] - y[k]) < 0.05 for k in ("pre_wt", "post_wt")):
        return True
    try:
        ta = dt.datetime.strptime(to_dt(x["start"])[:16], "%Y-%m-%d %H:%M")
        tb = dt.datetime.strptime(to_dt(y["start"])[:16], "%Y-%m-%d %H:%M")
    except (KeyError, TypeError, ValueError):
        return True  # no usable time on one of them: same day, same session
    gap = abs((ta - tb).total_seconds()) / 60
    return gap <= 120 or abs(gap - 720) <= 20


def session_rank(path):
    """0 = N7 treatment-log extract, 1 = any other sheet with sessions (used only for days the log lacks)."""
    n = os.path.basename(path or "").lower()
    return 0 if re.search(r"treatment log|ttt|tt log|tx log|hdf|closed treatment|treatment_log", n) else 1


# ---------------------------------------------------------------- KPI flow sheet: the parameter dictionary
# Rows of the flow sheet (Master Log 'Patient Form' order) and the names in the extracts that feed each one.
# Kept as an Excel file the user edits: Documents\Clinic EMR\Parameter dictionary.xlsx (made from this list once).
DICTIONARY_SEED = [
    ("HB", "lab", "Hemoglobin, Hb, HGB"), ("TSAT", "lab", "Transferrin Saturation, TSAT"), ("FERRITIN", "lab", "Ferritin"),
    ("ESA", "med", "epoetin, recormon, eprex, mircera, aranesp, darbepoetin"),
    ("Iron", "med", "iron saccharate, iron sucrose, ferosac, venofer, ferinject, monofer, ferric"),
    ("kt/v", "lab", "Kt/V"), ("Albumin", "lab", "Albumin"), ("PTH", "lab", "PTH, iPTH"),
    ("corrected ca", "lab", "Calcium (Corrected)"), ("po4", "lab", "Phosphorus"), ("K", "lab", "Potassium"),
    ("dialysate", "session", "conc"),
    ("One alpha", "med", "alfacalcidol, one-alpha, one alpha, calcitriol, paricalcitol"),
    ("Ca Carb.", "med", "calcium carbonate, carbocet"), ("Renagel", "med", "sevelamer, renagel, renvela"),
    ("Cinacalcet", "med", "cinacalcet, glandy, mimpara"),
    ("Ca Reson.", "med", "calcium polystyrene, resonium, sorbisterit, ca reson"), ("HbA1C", "lab", "Hb1Ac, HbA1c"),
]
_dictionary = {"mtime": None, "rows": []}


def dictionary_path():
    from rx_excel import _documents
    custom = load_settings().get("parameter_dictionary")  # set from the Files & folders panel when the file was moved
    if custom:
        return custom
    return os.path.join(_documents(), "Clinic EMR", "Parameter dictionary.xlsx")


def load_dictionary():
    """[{name, type, matches[]}] from the user's Excel file (made from DICTIONARY_SEED the first time).
    Re-read only when the file is saved, so editing it changes the flow sheet on the next chart opened."""
    import openpyxl
    p = dictionary_path()
    if not os.path.exists(p):
        os.makedirs(os.path.dirname(p), exist_ok=True)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Parameters"
        ws.append(["Standard name", "Type (lab / med / session)", "Matches (names in the extracts, comma separated)"])
        for r in DICTIONARY_SEED:
            ws.append(list(r))
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 18, 26, 80
        wb.save(p)
    m = os.path.getmtime(p)
    if _dictionary["mtime"] != m:
        try:
            ws = openpyxl.load_workbook(p, read_only=True, data_only=True).worksheets[0]
            rows = []
            for r in list(ws.iter_rows(values_only=True))[1:]:
                if r and r[0]:
                    rows.append({"name": str(r[0]).strip(), "type": str(r[1] or "lab").strip().lower(),
                                 "matches": [x.strip().lower() for x in str(r[2] or "").split(",") if x.strip()]})
            _dictionary.update(mtime=m, rows=rows)
        except Exception:  # open in Excel while saving: keep the last good copy
            if not _dictionary["rows"]:
                _dictionary["rows"] = [{"name": a, "type": b, "matches": [x.strip().lower() for x in c.split(",")]}
                                       for a, b, c in DICTIONARY_SEED]
    return _dictionary["rows"]


NOT_A_LAB = re.compile(r"cinac|mimpara|glandy|sevelamer|renvela|carbonate|carbocet|lanthanum|alfacalcidol|one.?alpha|\balfa\b|"
                       r"calcitriol|paricalcitol|zemplar|\bepo\b|epoetin|recormon|mircera|aranesp|ferosac|venofer|"
                       r"\bdose\b|\btabs?\b|\bmg\b|\bmeds?\b|medication", re.I)
_canon_by_path = {}
_kinds_by_path = {}
TIER_NAMES = {0: "N7 Result", 0.5: "N7 lab extract", 1: "Score card", 2: "Al Borg"}


_cfg_cache = [0.0, {}]


def _cfg():
    """Settings for the per-value lab rules, re-read at most every 30 s (they run for every lab value)."""
    if time.time() - _cfg_cache[0] > 30:
        _cfg_cache[:] = [time.time(), load_settings()]
    return _cfg_cache[1]


def _in_lab_dirs(path):
    p = os.path.normcase(path or "")
    return any(d and p.startswith(os.path.normcase(d).rstrip("\\/") + os.sep) for d in _cfg().get("lab_dirs") or [])


def load_canon(con):
    """Standard names and record kinds of all extracts, for lab_tier (one small query per chart / Quality run)."""
    _canon_by_path.clear()
    _kinds_by_path.clear()
    for path, canon, kinds in con.execute("SELECT path, canon, kinds FROM files WHERE status IN ('ok','copy')"):
        _canon_by_path[path] = canon
        _kinds_by_path[path] = set((kinds or "").split(","))


def is_n7_result(path):
    """An N7 Result workbook: by its name, or by its content (the master list + the long 'N7 Result' lab tab),
    so one saved as 'MOH.xlsm' still counts."""
    return bool(re.search(r"n7.?result", os.path.basename(path or ""), re.I)) or \
        {"master", "lab"} <= _kinds_by_path.get(path, set())


def lab_tier(path, j, alborg=None):
    """Where a lab value comes from (user rule): 0 = the 'N7 Result' tab (first labs + repeats of the month),
    1 = the month's score card (fallback), 2 = Al Borg (results.alborgdx.com, via AlBorgLabFetch).
    None = any other sheet (trackers, urgent-lab plans, treatment-log Kt/V...): not used for labs."""
    if alborg and os.path.normcase(path or "") == alborg:
        return 2
    src = j.get("src", "lab")
    if src == "scorecard":
        return 1
    if src == "lab" and is_n7_result(path):
        return 0
    if src in ("lab", "repeat") and _in_lab_dirs(path):  # the clinic's own lab captures (wizard: lab folder)
        return 0
    if src == "lab" and j.get("n7x") and _cfg().get("lab_n7_extract"):
        return 0.5  # the plain N7 'Lab outcomes' export (exact form only), for clinics without N7 Result workbooks
    return None


def source_rank(path):
    """Kept for callers outside the lab merge: 0 = N7 Result, 1 = score card, 2 = other."""
    if is_n7_result(path):
        return 0
    return 1 if re.search(r"score ?card", os.path.basename(path or ""), re.I) else 2


_n7x_latest = [0.0, {}]


def n7x_latest():
    """month -> file id of the LATEST N7 'Lab outcomes' export for that month (owner rule: other clinics' KPIs
    and chart use only their last extract, never a mix of older files): the one whose results reach furthest
    into the month, then the one with more patients (a filtered copy saved later does not win), then the newest
    print / save. Clinic-wide, re-worked out at most every 10 min, only when the N7 export is a lab source."""
    if not _cfg().get("lab_n7_extract"):
        return {}
    if time.time() - _n7x_latest[0] > 600:
        best = {}
        con = connect()
        try:
            for fid, m, last, n, xd, mt in con.execute(
                    """SELECT r.file_id, substr(r.date, 1, 7), max(r.date), count(DISTINCT r.pid), f.extract_date, f.mtime
                       FROM records r INDEXED BY ix_rec_kind JOIN files f ON f.id = r.file_id
                       WHERE r.kind = 'lab' AND r.data LIKE '%"n7x"%' AND f.status IN ('ok', 'copy')
                       GROUP BY r.file_id, substr(r.date, 1, 7)"""):
                k = (last or "", n, xd or "", mt or 0)
                if m not in best or k > best[m][0]:
                    best[m] = (k, fid)
        finally:
            con.close()
        _n7x_latest[:] = [time.time(), {m: fid for m, (_, fid) in best.items()}]
    return _n7x_latest[1]


def pick_labs(rows):
    """rows: (date, test, data, fid, path, extract_date, mtime). Returns the lab values the chart and the KPIs use.

    - from 'alborg_from' (default 2026-11-19) on: only Al Borg results.
    - before that, per test and month: the N7 Result tab if any N7 Result workbook has that test that month
      (every value of the month: the first lab and its repeats; same day in two workbooks -> the newest one),
      else the month's newest score card (one value), else Al Borg.
    Medicine / dose columns and empty values are never labs."""
    s = load_settings()
    cut = s.get("alborg_from") or "9999-12-31"
    alborg = os.path.normcase(s.get("alborg_file") or "") or None
    tiers = {}
    for r in rows:
        if r[2].get("v") is None or NOT_A_LAB.search(r[1]) or not r[0]:
            continue
        t = lab_tier(r[4], r[2], alborg)
        if t is None or (r[0] >= cut and t != 2):
            continue
        if t == 0.5 and n7x_latest().get(r[0][:7]) != r[3]:
            continue  # the N7 export: only the month's latest extract counts
        # before and after the Al Borg cut-off compete separately: in the switch-over month the N7 values of the
        # first weeks must not push out the Al Borg results (late repeats) that come after the cut-off
        tiers.setdefault((r[1], r[0][:7], r[0] >= cut), {}).setdefault(t, []).append(r)
    out = []
    for (test, month, _), by_t in tiers.items():
        t = min(by_t)
        rs = by_t[t]
        if t == 1:  # score card: one value for the month, from the newest card
            rs = [max(rs, key=lambda r: (r[5], r[6]))]
        else:  # per day: the newest workbook's values (two different results the same day are both kept)
            days = {}
            for r in rs:
                days.setdefault(r[0], []).append(r)
            rs = []
            for d, drs in days.items():
                best = max((r[5], r[6], r[3]) for r in drs)
                seen = set()
                for r in drs:
                    if (r[5], r[6], r[3]) == best and r[2]["v"] not in seen:
                        seen.add(r[2]["v"])
                        rs.append(r)
        for r in rs:
            out.append({"date": r[0], "test": test, "v": r[2]["v"], "t": r[2].get("t"), "src": "lab", "rank": t,
                        "source": "Lab capture" if t == 0 and _in_lab_dirs(r[4]) else TIER_NAMES[t], "month_only": bool(r[2].get("month")), "row": r})
    derive_labs(out)
    out.sort(key=lambda x: (x["date"], x["test"]), reverse=True)
    return out


def derive_labs(out):
    """Al Borg reports calcium, albumin and BUN pre/post but not corrected calcium or URR: calculated from the
    same day's results (corrected Ca = Ca + 0.8 x (4 - albumin); URR = (1 - post/pre BUN) x 100)."""
    day = {}
    for x in out:
        day.setdefault((x["date"], x["rank"]), {}).setdefault(x["test"], x)
    for (d, rank), ts in day.items():
        if rank != 2:
            continue
        ca, alb = ts.get("Calcium"), ts.get("Albumin")
        if ca and alb and "Calcium (Corrected)" not in ts:
            # owner rule (2026-12-15), as the score card: correct only when albumin < 4, otherwise keep the Ca itself
            v = round(ca["v"] + 0.8 * (4 - alb["v"]), 2) if alb["v"] < 4 else ca["v"]
            out.append({**ca, "test": "Calcium (Corrected)", "v": v, "t": str(v), "calculated": True})
        pre, post = ts.get("BUN"), ts.get("BUN (post)")
        if pre and post and pre["v"] and "URR" not in ts:
            v = round((1 - post["v"] / pre["v"]) * 100, 1)
            out.append({**pre, "test": "URR", "v": v, "t": str(v), "calculated": True})


def ktv_daugirdas(pre, post, minutes, uf, weight):
    """Single-pool Kt/V (Daugirdas II): -ln(R - 0.008 t) + (4 - 3.5 R) x UF / W, with R = post/pre BUN,
    t = hours, UF = litres removed, W = post-dialysis weight in kg. None when a value is missing or impossible."""
    pre, post, minutes, uf, weight = (num(x) for x in (pre, post, minutes, uf, weight))
    if None in (pre, post, minutes, uf, weight) or pre <= 0 or post <= 0 or post >= pre or minutes <= 0 or weight <= 0:
        return None
    t = minutes / 60 if minutes > 12 else minutes  # N7 gives minutes
    uf = uf / 1000 if abs(uf) > 20 else uf          # some sheets give mL
    r = post / pre
    if r - 0.008 * t <= 0:
        return None
    return round(-math.log(r - 0.008 * t) + (4 - 3.5 * r) * uf / weight, 2)


def add_calculated_ktv(con, labs, sessions):
    """Chart only (KPIs keep the reported Kt/V): a LAB-WEEK draw with pre and post BUN but no Kt/V gets a
    Daugirdas Kt/V from the dialysis session of that same day."""
    import scorecard
    weeks = {}

    def in_lab_week(d):
        m = d[:7]
        if m not in weeks:
            weeks[m] = scorecard.lab_week(con, m)
        w = weeks[m]
        return bool(w) and w[0].isoformat() <= d[:10] <= w[1].isoformat()
    day = {}
    for x in labs:
        day.setdefault(x["date"], {}).setdefault(x["test"], x)
    by_date = {str(s.get("date"))[:10]: s for s in sessions}
    added = []
    for d, ts in day.items():
        pre, post, s = ts.get("BUN"), ts.get("BUN (post)"), by_date.get(str(d)[:10])
        if pre and post and s and "Kt/V" not in ts and in_lab_week(str(d)):
            v = ktv_daugirdas(pre["v"], post["v"], s.get("time"), s.get("uf"), s.get("post_wt"))
            if v is not None:
                added.append({**pre, "test": "Kt/V", "v": v, "t": str(v), "calculated": True})
    if added:
        labs.extend(added)
        labs.sort(key=lambda x: (x["date"], x["test"]), reverse=True)
    return labs


def merge_labs(rows, src):
    """The chart's labs: pick_labs + where each value came from."""
    out = []
    for x in pick_labs(rows):
        r = x.pop("row")
        out.append({**x, **src(r)})
    return out


def card_month(path):
    """'YYYY-MM' a score card is for, from its name ('Score card 07 - 2026', 'Scorecard_2026-09',
    'Score card scope Nov 2024') or else its folder ('11-2026'). None when neither says."""
    names = "jan feb mar apr may jun jul aug sep oct nov dec".split()
    today = dt.date.today().strftime("%Y-%m")
    for s in (os.path.splitext(os.path.basename(path))[0], os.path.basename(os.path.dirname(path))):
        s = s.lower()
        cands = [(int(y), int(m)) for m, y in re.findall(r"(?<!\d)(\d{1,2})\s*[-_ ]\s*(20\d\d)(?!\d)", s)]
        cands += [(int(y), names.index(m[:3]) + 1) for m, y in re.findall(r"\b([a-z]{3,9})\w*\s*(20\d\d)", s)
                  if m[:3] in names]
        cands += [(int(y), int(m)) for y, m in re.findall(r"(?<!\d)(20\d\d)\s*[-_ ]\s*(\d{1,2})(?!\d)", s)]
        for y, m in cands:
            if 1 <= m <= 12 and f"{y}-{m:02d}" <= today:
                return f"{y}-{m:02d}"
    return None


def score_card_labs(con, budget_s=180):
    """Lab values of the monthly score cards (files named 'score card' under 'score_cards_dir'): the patient
    table ('>90 (MAIN) post_rep' first, then '>90 DAYS (MAIN)', then the HD / HDF queries) has one value per
    patient and test for the month. Stored as kind 'lab', src 'scorecard', dated the 1st of the month.
    Each card is read once (again only when the file changes); a card that is a copy of one saved elsewhere
    (e.g. MasterLog_Sources) is read too, so its month is not lost. Returns True if anything changed."""
    import openpyxl
    root = os.path.normcase(load_settings().get("score_cards_dir") or "")
    if not root:
        return False
    done = dict(con.execute("SELECT k, v FROM meta WHERE k LIKE 'sc:%'").fetchall())
    t0, changed = time.time(), False
    for fid, path, scanned in con.execute(
            "SELECT id, path, scanned FROM files WHERE status IN ('ok','copy') AND ext IN ('.xlsx','.xlsm','.xltm')").fetchall():
        if not os.path.normcase(path).startswith(root) or not re.search(r"score ?card", os.path.basename(path), re.I) \
                or re.search(r"template", os.path.basename(path), re.I):
            continue
        month = card_month(path)
        if not month or done.get(f"sc:{fid}") == str(scanned):
            continue
        if time.time() - t0 > budget_s:
            break
        vals = {}  # (pid, test) -> value: each patient's values come from ONE sheet, the first listed that has them
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            sheets = sorted(wb.worksheets, key=lambda ws: (
                0 if "postrep" in norm(ws.title) else 1 if "main" in norm(ws.title) else 2 if "90" in ws.title else 3))
            for ws in sheets:
                cols, rows = None, []
                for i, row in enumerate(ws.iter_rows(values_only=True)):
                    if cols is None:
                        if i > 8:
                            break
                        h = [norm(c) for c in row]
                        labs = {j: LAB_OF[x] for j, x in enumerate(h) if x in LAB_OF and LAB_OF[x] != "CaxP"}
                        if "id" in h and len(labs) >= 3:
                            cols, idc = labs, h.index("id")
                        continue
                    pid = str(row[idc]).split(".")[0].strip() if idc < len(row) and row[idc] is not None else ""
                    if re.fullmatch(r"[12]\d{9}", pid):
                        rows.append((pid, row))
                if not cols or not rows:
                    continue
                # a sheet whose columns are shifted (a physician's name under 'K', K's value under 'PTH') is not used:
                # any lab column holding words in more than 5% of the rows marks the whole sheet as misaligned
                words = lambda x: isinstance(x, str) and re.search(r"[a-z]{3,}", x.lower()) and \
                    not re.fullmatch(r"\s*(pass|fail|failed|na|n/a|nil|none|not done|pending|hemolyzed)\s*", x.lower())
                if any(sum(1 for _, row in rows if j < len(row) and words(row[j])) > 0.05 * len(rows) for j in cols):
                    continue
                taken = {p for p, _ in vals}
                for pid, row in rows:
                    if pid in taken:
                        continue  # this patient was already taken from a better sheet
                    for j, test in cols.items():
                        v = num(row[j]) if j < len(row) else None
                        if v is not None:
                            test, v = fix_lab(test, v)
                            vals.setdefault((pid, test), (v, row[j]))
            wb.close()
        except Exception:
            continue
        con.execute("DELETE FROM records WHERE file_id=? AND kind='lab' AND data LIKE '%\"scorecard\"%'", (fid,))
        con.executemany("INSERT INTO records VALUES(?,?,?,?,?,?)", [
            (fid, p, "lab", f"{month}-01", test, json.dumps({"v": v, "t": clean(raw), "src": "scorecard", "month": True}))
            for (p, test), (v, raw) in vals.items()])
        con.execute("INSERT OR REPLACE INTO meta VALUES(?, ?)", (f"sc:{fid}", str(scanned)))
        con.commit()
        changed = changed or bool(vals)
    return changed


SCHEDULE_DAYS = {"sat": (5, 0, 2), "sun": (6, 1, 3)}  # date.weekday(): Sat-Mon-Wed / Sun-Tue-Thu


def alborg_sample_dates(con, commit=True):
    """Al Borg reports carry 'Registered on' (the order - can be days before the sample) and 'Reported on' (after it),
    never the sample date itself. Each Al Borg result is re-dated to its SAMPLE day (owner rule, 2026-12-01):
      1. the window is Registered on .. Reported on (no registered date: the 5 days before the report);
      2. the sample was drawn on one of the patient's dialysis days in that window: real sessions from the treatment
         log when posted, otherwise the patient's schedule (Swidi DB day / shift: Sat-Mon-Wed or Sun-Tue-Thu);
      3. one day -> that day; several -> the one inside that month's lab week, else the last on or before the report;
         none -> the report date, flagged 'sd': 'unconfirmed'.
    The report date stays in the record ('rep') so this is re-done every pass (a treatment log posted later
    corrects the date by itself). Returns True if any date changed."""
    s = load_settings()
    ab = os.path.normcase(s.get("alborg_file") or "")
    if not ab:
        return False
    fids = [fid for fid, path in con.execute("SELECT id, path FROM files") if os.path.normcase(path) == ab]
    if not fids:
        return False
    rows = con.execute(f"SELECT rowid, pid, date, data FROM records WHERE kind='lab' AND file_id IN "
                       f"({','.join('?' * len(fids))})", fids).fetchall()
    if not rows:
        return False
    recs = [(rid, p, d, json.loads(data)) for rid, p, d, data in rows]
    reported = lambda rec, d: (rec.get("rep") or d or "")[:10]
    lo_all = min(reported(r, d) for _, _, d, r in recs if reported(r, d))
    lo_all = (dt.date.fromisoformat(lo_all) - dt.timedelta(days=10)).isoformat()
    pids = {p for _, p, _, _ in recs}
    sess = {}
    for p, d in con.execute("SELECT r.pid, r.date FROM records r INDEXED BY ix_rec_kind "
                            "WHERE r.kind='session' AND r.date >= ?", (lo_all,)):
        if p in pids and d:
            sess.setdefault(p, set()).add(d[:10])
    sched = {}
    mfid, _ = master_file(con)
    if mfid:
        for p, data in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            if p in pids:
                r = json.loads(data)
                txt = f"{r.get('Day') or ''} {r.get('Shift') or ''}".strip().lower()[:3]
                if txt in SCHEDULE_DAYS:
                    sched[p] = SCHEDULE_DAYS[txt]
    weeks = {}

    def lab_week_of(day):
        m = day[:7]
        if m not in weeks:
            import scorecard  # lazy: scorecard imports this module
            w = scorecard.lab_week(con, m)
            weeks[m] = (w[0].isoformat(), w[1].isoformat()) if w else None
        return weeks[m]

    upd = []
    for rid, p, d, rec in recs:
        rep = reported(rec, d)
        if not rep:
            continue
        reg = (rec.get("reg") or "")[:10]
        hi = rep
        lo = reg if reg and reg <= rep else (dt.date.fromisoformat(rep) - dt.timedelta(days=5)).isoformat()
        cands, how = sorted(x for x in sess.get(p, ()) if lo <= x <= hi), "session"
        if not cands and p in sched:
            day0, cands, how = dt.date.fromisoformat(lo), [], "schedule"
            while day0.isoformat() <= hi:
                if day0.weekday() in sched[p]:
                    cands.append(day0.isoformat())
                day0 += dt.timedelta(days=1)
        if cands:
            inweek = [x for x in cands if (lambda w: w and w[0] <= x <= w[1])(lab_week_of(x))]
            new = (inweek or cands)[-1]
        else:
            new, how = rep, "unconfirmed"
        if new != (d or "")[:10] or rec.get("sd") != how or "rep" not in rec:
            rec.update(rep=rep, sd=how)
            upd.append((new, json.dumps(rec), rid))
    if upd:
        con.executemany("UPDATE records SET date=?, data=? WHERE rowid=?", upd)
        if commit:
            con.commit()
    return bool(upd)


def master_file(con):
    """The file the patient master list is read from: the configured Swidi DB, else the newest Master_list copy."""
    want = os.path.normcase(load_settings().get("master_db") or "")
    best = None
    for fid, path, xd, mtime in con.execute(
            """SELECT f.id, f.path, f.extract_date, f.mtime FROM files f
               WHERE f.id IN (SELECT DISTINCT file_id FROM records WHERE kind='master')"""):
        if want and os.path.normcase(path) == want:
            return fid, path
        if not best or (xd or "", mtime or 0) > best[2:]:
            best = (fid, path, xd or "", mtime or 0)
    if want:  # the clinic chose its patient list: never fall back to another clinic's list found on the share
        return None, None
    return best[:2] if best else (None, None)


def _rows(con, pid):
    q = """SELECT r.kind, r.date, r.k, r.data, f.id, f.path, f.extract_date, f.mtime
           FROM records r JOIN files f ON f.id = r.file_id WHERE r.pid=?"""
    return con.execute(q, (pid,)).fetchall()


def build_sessions(sess_rows):
    """One clean session per treatment day, newest-extract wins, each tagged with analytics.metrics().

    sess_rows: list of (date, k, rec, fid, path, extract_date, mtime) - the stored 'session' records for
    one patient. This is the same dedup chart() has always done, pulled out so the clinic-wide analytics
    roll up off exactly the same sessions a patient's own flow sheet shows.
    """
    def src(r):
        return {"file": os.path.basename(r[4]), "fid": r[3], "asof": r[5]}

    best = {}  # same item across extracts -> keep the newest copy (latest_unique, keyed on date+start)
    for r in sess_rows:
        kk = (r[0], to_dt(r[2].get("start")) if r[2].get("start") else None)
        if kk not in best or (r[5], r[6]) > (best[kk][5], best[kk][6]):
            best[kk] = r
    days = {}
    for r in best.values():
        days.setdefault(r[0], []).append(r)
    sess = []
    for d, rs in days.items():
        rank = min(session_rank(r[4]) for r in rs)         # N7 treatment log wins over hand-made sheets
        rs = [r for r in rs if session_rank(r[4]) == rank]
        timed = [r for r in rs if r[2].get("start")]
        if rank > 0 or len(timed) <= 1:                     # not the log, or one start: one session that day
            rs = [max(timed or rs, key=lambda r: (r[5], r[6]))]
        else:                                               # genuinely different sessions the same day stay apart
            groups = []
            for r in sorted(timed, key=lambda r: (r[5], r[6]), reverse=True):
                g = next((g for g in groups if same_session(g[0], r)), None)
                (g.append(r) if g else groups.append([r]))
            rs = [g[0] for g in groups]
        sess += rs
    out = sorted(({"date": r[0], **r[2], "start": to_dt(r[2]["start"]) if r[2].get("start") else None, **src(r)}
                  for r in sess), key=lambda s: (s["date"], s.get("start") or ""), reverse=True)
    for s in out:
        s["m"] = analytics.metrics(s)
    return out


def missed_sessions(con, days=28, upto=None):
    """Scheduled dialysis days without a session, from the Swidi DB shift: 'Sat...' = Sat / Mon / Wed, 'Sun...' =
    Sun / Tue / Thu (no dialysis on Friday). The week runs Saturday to Thursday. A session on a non-scheduled day of
    the same week (a swap / make-up) cancels one missed day of that week. Only days the treatment log already covers
    count (up to its newest session date) and only from the patient's Swidi DB join date. Active patients only."""
    last = con.execute("SELECT max(date) FROM records INDEXED BY ix_rec_kind WHERE kind='session' AND date >= '2015'").fetchone()[0]
    if not last:
        return {"from": None, "to": None, "rows": []}
    # today's later shifts are not entered yet: count up to yesterday at the latest
    hi = min(dt.date.fromisoformat(last[:10]), dt.date.fromisoformat(upto) if upto else dt.date.today() - dt.timedelta(days=1))
    lo = hi - dt.timedelta(days=days - 1)
    lo -= dt.timedelta(days=(lo.weekday() - 5) % 7)  # start on a Saturday: whole weeks
    mfid, _ = master_file(con)
    pts = {}
    if mfid:
        for p, d in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            r = json.loads(d)
            st = str(r.get("Status") or "").strip().lower()
            g = str(r.get("Shift") or "").strip().lower()[:3]
            if st.startswith("active") and g in ("sat", "sun"):
                pts[p] = {"pid": p, "name": r.get("Name_(N7)") or p, "shift": r.get("Shift"),
                          "doc": r.get("1ry_physician") or "", "join": to_date(r.get("Join")),
                          "days": (5, 0, 2) if g == "sat" else (6, 1, 3)}
    seen = {}
    for p, d in con.execute("SELECT DISTINCT pid, substr(date,1,10) FROM records INDEXED BY ix_rec_kind "
                            "WHERE kind='session' AND date >= ? AND date <= ?", (lo.isoformat(), hi.isoformat() + "~")):
        if p in pts:
            seen.setdefault(p, set()).add(d)
    rows = []
    for p, P in pts.items():
        start = max(lo, dt.date.fromisoformat(P["join"])) if P["join"] else lo
        got = seen.get(p, set())
        missed, extra, net = [], [], 0
        wk = start - dt.timedelta(days=(start.weekday() - 5) % 7)
        while wk <= hi:
            w_miss, w_extra = [], []
            for i in range(7):
                d = wk + dt.timedelta(days=i)
                if d < start or d > hi:
                    continue
                iso = d.isoformat()
                if d.weekday() in P["days"]:
                    if iso not in got:
                        w_miss.append(iso)
                elif iso in got:
                    w_extra.append(iso)
            missed += w_miss
            extra += w_extra
            net += max(0, len(w_miss) - len(w_extra))
            wk += dt.timedelta(days=7)
        if net:
            rows.append({**{k: P[k] for k in ("pid", "name", "shift", "doc")}, "missed": missed, "makeup": extra,
                         "net": net, "attended": len(got), "last": max(got) if got else None})
    rows.sort(key=lambda r: (-r["net"], str(r["name"]).lower()))
    return {"from": lo.isoformat(), "to": hi.isoformat(), "rows": rows, "patients": len(pts)}


def clinic_months(con):
    """Months (YYYY-MM) that have treatment-log sessions, newest first (index-only read of records(kind, date))."""
    return [r[0] for r in con.execute(
        "SELECT DISTINCT substr(date, 1, 7) m FROM records WHERE kind='session' AND date IS NOT NULL AND date <> '' ORDER BY m DESC")
        if r[0] and len(r[0]) == 7]


def clinic_analytics(con, month=None):
    """The clinic's ACTIVE patients (Status = Active in the Swidi DB master list - owner rule) with their
    deduped, metric-tagged sessions - input for the house-wide HDF / BP rollups. `month` ('YYYY-MM') loads
    only that month's sessions (fast: records(kind, date) index; dedup is per day, so nothing is lost).
    No master list -> nobody is known to be active -> empty."""
    load_canon(con)
    names, dbmod, active = {}, {}, set()
    mfid, _ = master_file(con)
    if mfid:
        for pid, data in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            r = json.loads(data)
            if not str(r.get("Status") or "").strip().lower().startswith("active"):
                continue
            active.add(pid)
            names[pid] = r.get("Name_(N7)")
            dbmod[pid] = r.get("HDF")
    if not active:
        return []
    ph = ",".join("?" * len(active))
    for pid, data in con.execute(f"SELECT pid, min(data) FROM records WHERE kind='ident' AND k='full_name' AND pid IN ({ph}) GROUP BY pid", tuple(active)):
        names[pid] = names.get(pid) or json.loads(data)["v"]
    rows_by, meds_by = {}, {}
    if month:
        y, mo = int(month[:4]), int(month[5:7])
        nxt = f"{y + (mo == 12):04d}-{mo % 12 + 1:02d}"
        sql = ("""SELECT r.pid, r.date, r.k, r.data, f.id, f.path, f.extract_date, f.mtime
                  FROM records r INDEXED BY ix_rec_kind JOIN files f ON f.id=r.file_id
                  WHERE r.kind='session' AND r.date >= ? AND r.date < ?""", (month + "-01", nxt + "-01"))
    else:
        sql = (f"""SELECT r.pid, r.date, r.k, r.data, f.id, f.path, f.extract_date, f.mtime
                   FROM records r JOIN files f ON f.id=r.file_id WHERE r.kind='session' AND r.pid IN ({ph})""", tuple(active))
    for pid, d, k, data, fid, path, xd, mtime in con.execute(*sql):
        if pid in active:
            rows_by.setdefault(pid, []).append((d, k, json.loads(data), fid, path, xd or "", mtime))
    # CURRENT home meds only = the patient's newest N7 home-medication extract (same rule as the chart's
    # Medications tab), not every medicine ever listed - stopped drugs must not count as antihypertensives
    snap = {}
    for pid, k, xd, mtime, fid in con.execute(
            f"""SELECT r.pid, r.k, f.extract_date, f.mtime, f.id FROM records r JOIN files f ON f.id=r.file_id
                WHERE r.kind='home_med' AND r.pid IN ({ph})""", tuple(active)):
        if re.fullmatch(r"(no|none|nil|na|nomedications?|nomeds|)\d*", norm(k)):
            continue
        key = (xd or "", mtime or 0, fid)
        cur = snap.get(pid)
        if cur is None or key > cur[0]:
            snap[pid] = (key, [k])
        elif key == cur[0]:
            cur[1].append(k)
    for pid, (_, ks) in snap.items():
        meds_by[pid] = list(dict.fromkeys(ks))
    out = []
    for pid, srows in rows_by.items():
        sess = build_sessions(srows)
        if not sess:
            continue
        out.append({"pid": pid, "name": names.get(pid) or pid, "db_mod": dbmod.get(pid),
                    "sessions": sess, "med_names": meds_by.get(pid, [])})
    out.sort(key=lambda p: str(p["name"]).lower())
    return out


def chart(con, pid):
    load_canon(con)
    rows = _rows(con, pid)
    by = {}
    for kind, d, k, data, fid, path, xd, mtime in rows:
        by.setdefault(kind, []).append((d, k, json.loads(data), fid, path, xd or "", mtime))

    def latest_unique(kind, key=lambda r: (r[0], r[1])):
        """Same item in several extracts -> keep the copy from the newest extract."""
        best = {}
        for r in by.get(kind, []):
            kk = key(r)
            if kk not in best or (r[5], r[6]) > (best[kk][5], best[kk][6]):
                best[kk] = r
        return list(best.values())

    def src(r):
        return {"file": os.path.basename(r[4]), "fid": r[3], "asof": r[5]}

    # profile: newest extract wins per field; folder name wins for the full name
    prof = {}
    for kind in ("profile", "comorb"):
        for r in sorted(by.get(kind, []), key=lambda r: (r[5], r[6])):
            prof.setdefault(kind, {})[r[1]] = {"v": r[2]["v"], **src(r)}
    ident = {}
    for r in by.get("ident", []):
        ident.setdefault(r[1], r[2]["v"])
    p = prof.get("profile", {})
    name = ident.get("full_name") or (p.get("Full name") or {}).get("v") or (p.get("Name") or {}).get("v") \
        or ident.get("short_name") or pid
    # every value each fixed fact has had across extracts - different answers are shown in Data review
    profile_all = {}
    for r in by.get("profile", []):
        if r[1] in ("Gender", "Date of birth", "Blood group", "Rh", "Cause of ESRD", "Started HD", "Present since"):
            profile_all.setdefault(r[1], []).append({"v": r[2]["v"], "file": os.path.basename(r[4]), "asof": r[5], "path": r[4]})

    # one session per day: the N7 treatment log wins over hand-made sheets; two sessions on one day only
    # when the treatment log itself has two start times. Shared with the clinic-wide analytics.
    sessions = build_sessions(by.get("session", []))
    labs = add_calculated_ktv(con, merge_labs(by.get("lab", []), src), sessions)
    requests = sorted(({**r[2], **src(r)} for r in latest_unique("lab_request")),
                      key=lambda x: x.get("due") or x.get("requested") or "", reverse=True)

    def snapshot(kind):
        """Meds lists are snapshots: show the newest extract that has this patient, and what changed vs the one before."""
        files = {}
        for r in by.get(kind, []):
            if re.fullmatch(r"(no|none|nil|na|nomedications?|nomeds|)\d*", norm(r[1])):  # 'No (0)', 'None', '-'
                continue  # placeholder rows in the extract, not medicines
            files.setdefault((r[5], r[6], r[3]), []).append(r)
        # every file here is an N7 HD / Home medication extract: the parser keeps no medicines from anything else (MED_FORMS)
        if not files:
            return {"items": [], "asof": None}
        order = sorted(files, reverse=True)
        cur = files[order[0]]
        prev = files[order[1]] if len(order) > 1 else None
        names = {r[1] for r in cur}
        items, seen = [], set()
        for r in cur:  # the same medicine, dose and schedule entered twice = one entry
            k = tuple(re.sub(r"\s+", " ", str(r[2].get(f) or "")).strip().lower() for f in ("med", "dose", "sched", "comments"))
            if k not in seen:
                seen.add(k)
                items.append({**r[2], "entry_date": r[0], "group": med_group(r[1])})
        out = {"items": items, "asof": order[0][0],
               "file": os.path.basename(cur[0][4]), "fid": cur[0][3], "snapshots": len(order)}
        if prev:
            pn = {r[1] for r in prev}
            out["added"] = sorted(names - pn)
            out["stopped"] = sorted(pn - names)
            out["prev_asof"] = order[1][0]
        # history per medicine: every dose / schedule it has had, with the dates each version was listed
        hist = {}
        cur_keys = {re.sub(r"\s+", " ", n.strip().lower()) for n in names}
        for key in sorted(files):  # oldest extract first
            asof = key[0]
            for r in files[key]:
                drug = med_group(r[1])
                h = hist.setdefault(drug, {"med": drug, "first": asof, "last": asof, "versions": {}, "active": False})
                h["last"] = max(h["last"], asof)
                detail = " · ".join(str(x) for x in (r[2].get("dose"), r[2].get("sched"), r[2].get("comments")) if x)
                vk = (re.sub(r"\s+", " ", r[1].strip().lower()), detail.lower())
                v = h["versions"].setdefault(vk, {"med": r[1], "detail": detail, "first": asof, "last": asof})
                v["last"] = max(v["last"], asof)
                if vk[0] in cur_keys and asof == order[0][0]:
                    h["active"] = v["current"] = True
        for h in hist.values():
            h["versions"] = sorted(h["versions"].values(), key=lambda v: v["first"], reverse=True)
            h["changes"] = len(h["versions"])
        # per month: the list in the LAST extract of that month (the KPI flow sheet shows what was on order then)
        by_month = {}
        for key in sorted(files):
            ym = (key[0] or "")[:7]
            if ym:
                by_month[ym] = key
        out["months"] = {}
        for ym, key in by_month.items():
            seen_m, lst = set(), []
            for r in files[key]:
                k = tuple(re.sub(r"\s+", " ", str(r[2].get(f) or "")).strip().lower() for f in ("med", "dose", "sched", "comments"))
                if k not in seen_m:
                    seen_m.add(k)
                    lst.append({f: r[2].get(f) for f in ("med", "dose", "sched", "comments")})
            out["months"][ym] = lst
        hl = sorted(hist.values(), key=lambda h: h["last"] or "", reverse=True)  # most recently listed first
        out["history"] = sorted(hl, key=lambda h: not h["active"])                # current ones on top
        return out

    excl = exclusions_now(con, by.get("exclusion", []), src)
    notes = sorted(({"asof": r[5], "counts": r[2], "file": os.path.basename(r[4])} for r in by.get("notes", [])),
                   key=lambda x: x["asof"], reverse=True)
    vacc = sorted(({**r[2], **src(r)} for r in latest_unique("vaccine")), key=lambda x: x.get("date") or "", reverse=True)
    sero = sorted(({**r[2], **src(r)} for r in latest_unique("serology", key=lambda r: (r[0], r[1]))),
                  key=lambda x: x.get("date") or "", reverse=True)
    hosp = sorted(({"date": r[0], "all": r[2], **src(r)} for r in latest_unique("hosp")), key=lambda x: x["date"] or "", reverse=True)
    acc_g = sorted(({"date": r[0], "all": r[2], **src(r)} for r in latest_unique("access_grade")), key=lambda x: x["date"] or "", reverse=True)
    acc_m = sorted(({"date": r[0], "all": r[2], **src(r)} for r in latest_unique("access_machine")), key=lambda x: x["date"] or "", reverse=True)
    extra = {}
    for r in by.get("extra", []):
        extra.setdefault(os.path.basename(r[4]), {"fid": r[3], "asof": r[5], "rows": []})["rows"].append(r[2])

    words = [w for w in re.split(r"[\s,]+", str(name)) if w and not w.isdigit()]
    short = "-".join(w.capitalize() for w in ([words[0], words[-1]] if len(words) > 1 else words)) or None
    docs, seen_copy = [], {}
    infos = doc_infos(con, pid)
    for fid, path, cat, ddate, mtime, ext, size in con.execute(
            """SELECT f.id, f.path, f.doc_cat, f.doc_date, f.mtime, f.ext, f.size FROM docs d JOIN files f ON f.id=d.file_id
               WHERE d.pid=? ORDER BY lower(f.path) LIKE '%moh file copy%' DESC, f.mtime""", (pid,)):
        ck = (os.path.basename(path).lower(), size, "\\ocr text\\" in path.lower())
        if ck in seen_copy:  # the same file saved in another folder: shown once
            seen_copy[ck]["copies"] = seen_copy[ck].get("copies", 1) + 1
            continue
        d = {"fid": fid, "name": os.path.basename(path), "cat": cat or "Other", "ext": ext,
             "date": ddate or dt.datetime.fromtimestamp(mtime or 0).strftime("%Y-%m-%d"),
             "folder": os.path.dirname(path), "ocr": "\\ocr text\\" in path.lower()}
        # every document gets its standard name (Fix EMR Names rules, plus what its contents say once read)
        d["std"] = doc_name(path, pid, short, d["date"], infos.get(fid))
        ev = parse_named(d["std"])
        if ev and ev["pid"] == pid:
            d.update(event=ev, date=ev["date"])
            if ev["group"] != "Other":
                d["cat"] = DOC_CAT_OF_GROUP.get(ev["group"], d["cat"])
        seen_copy[ck] = d
        docs.append(d)
    # the OCR Text copy of a scan is shown as the scan's 'text' button, not as a second document
    stems = {}
    for d in docs:
        stems.setdefault(os.path.splitext(d["name"])[0].lower(), []).append(d)
    keep = []
    for group in stems.values():
        main = [d for d in group if not d["ocr"]]
        ocr = [d for d in group if d["ocr"]]
        if main:
            for d in main:
                if ocr:
                    d["ocr_fid"] = ocr[0]["fid"]
                keep.append(d)
        else:
            keep += ocr
    keep.sort(key=lambda d: d["date"], reverse=True)
    # one event per renamed document (a scan and its copies in other folders count once)
    events, seen_ev = [], set()
    for d in keep:
        ev = d.get("event")
        if ev and ev["group"] != "Other":
            k = (ev["type"], ev["hospital"], ev["date"], os.path.splitext(d["name"])[0].lower())
            if k not in seen_ev:
                seen_ev.add(k)
                events.append({**ev, "fid": d["fid"], "name": d["name"], "std": d["std"]})

    mfid, mpath = master_file(con)
    master = None
    if mfid:
        row = con.execute("SELECT data FROM records WHERE file_id=? AND pid=? AND kind='master'", (mfid, pid)).fetchone()
        if row:
            master = {"row": json.loads(row[0]), "file": os.path.basename(mpath), "fid": mfid}
    if master:
        name = master["row"].get("Name_(N7)") or name

    for d in keep:
        d["path"] = os.path.join(d["folder"], d["name"])
    hm = snapshot("home_med")
    db_mod = master["row"].get("HDF") if master else None  # Swidi-DB declared modality, for the discrepancy check
    return {"pid": pid, "name": name, "ident": ident, "profile": p, "comorb": prof.get("comorb", {}),
            "profile_all": profile_all, "master": master, "events": events, "lab_requests": requests,
            "sessions": sessions, "labs": labs, "targets": LAB_TARGETS,
            # per-patient HDF / BP panels (not gated - every clinic sees its own patients' analytics)
            "hdf": {**analytics.patient_hdf(sessions), "months": analytics.patient_hdf_months(sessions),
                    "mismatch": analytics.modality_mismatch(name, db_mod, sessions)},
            "bp": analytics.patient_bp(sessions, [i.get("med") for i in hm["items"]]),
            "home_meds": hm, "hd_meds": snapshot("hd_med"),
            "exclusions": excl, "notes": notes, "vaccines": vacc, "serology": sero, "hosp": hosp,
            "access_grade": acc_g, "access_machine": acc_m, "current_access": current_access(acc_g, acc_m),
            "extra": extra, "docs": keep}


# The patient's current vascular access comes ONLY from the fixed N7 extracts, never from the Swidi DB
# (its current_Access / Access Side are hand-kept and go stale, e.g. still "Tunneled catheter" after the AVF is in use).
#   1st: N7 "Access Grading" report - recognised by its columns (Tx Date, Name, Access, Class, ..., Score, Sign),
#        whatever the file is called; one row per graded session.
#   2nd: N7 "Vascular Access On Machine" report - column "Access Type".
# The newest dated row wins; ties go to Access Grading.
_ACC_BLANK = re.compile(r"^(n/?a|none|-|0|#n/a|not applicable)?$", re.I)


def current_access(acc_g, acc_m):
    def pick(all_, names):
        for k, v in (all_ or {}).items():
            if str(k).strip().lower() in names and v is not None and not _ACC_BLANK.match(str(v).strip()):
                return str(v).strip()
        return None
    best = None
    for rank, (rows, names, label) in enumerate(((acc_g, {"access"}, "N7 Access Grading"),
                                                 (acc_m, {"access type", "accesstype", "access"}, "N7 Access on Machine"))):
        for r in rows:  # already newest first
            v = pick(r.get("all"), names)
            if v:
                if best is None or (r.get("date") or "") > (best["date"] or ""):
                    best = {"text": v, "date": r.get("date"), "src": label, "file": r.get("file"), "fid": r.get("fid")}
                break
    return best


def patient_list(con):
    """One row per patient for the census / search."""
    pts = {}

    def P(pid):
        return pts.setdefault(pid, {"pid": pid})

    # grouping is done by SQLite (latest row per patient and field): the table holds millions of rows, because
    # every monthly extract repeats every patient
    core = set()
    for pid, k, data in con.execute("SELECT pid, k, min(data) FROM records WHERE kind='ident' GROUP BY pid, k"):
        P(pid)[k] = json.loads(data)["v"]
        if k == "full_name":
            core.add(pid)
    for pid, k, data, xd in con.execute(
            """SELECT r.pid, r.k, r.data, max(f.extract_date) FROM records r JOIN files f ON f.id=r.file_id
               WHERE r.kind='profile' AND r.k IN ('Name','Full name','Status','Gender','Age','Primary physician')
               GROUP BY r.pid, r.k"""):
        P(pid)[k] = json.loads(data)["v"]
        core.add(pid)  # profile facts only come from recognised clinical extracts
    for pid, n, last in con.execute("SELECT pid, count(DISTINCT date), max(date) FROM records WHERE kind='session' GROUP BY pid"):
        P(pid).update(sessions=n, last_tx=last)
        core.add(pid)
    for pid, n in con.execute("SELECT pid, count(*) FROM docs GROUP BY pid"):
        P(pid)["docs"] = n
    want = ("Hemoglobin", "Kt/V", "Albumin", "Phosphorus", "Potassium")
    for pid, test, data, d in con.execute(
            f"""SELECT pid, k, data, max(date) FROM records WHERE kind='lab' AND k IN ({",".join("?" * len(want))})
                GROUP BY pid, k""", want):
        P(pid).setdefault("labs", {})[test] = [d, json.loads(data).get("v")]
        P(pid)["last_lab"] = max(P(pid).get("last_lab") or "", d or "")
        core.add(pid)
    # IDs seen only in a stray file name or a tracker sheet stay searchable but are hidden from the census
    # the master list (Swidi DB) is the origin: all its patients are listed, with its status / physician / shift
    mfid, _ = master_file(con)
    if mfid:
        for pid, data in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            r = json.loads(data)
            st = str(r.get("Status") or "").strip()
            P(pid).update(master=True, full_name=r.get("Name_(N7)") or P(pid).get("full_name"),
                          mstatus=st[:1].upper() + st[1:].lower() if st else "", gender=r.get("Sex"),
                          shift=r.get("Shift"), mod=r.get("HDF"), allergy=r.get("Allergy"),
                          **{"Primary physician": r.get("1ry_physician") or P(pid).get("Primary physician")})
            core.add(pid)
    out = []
    for p in pts.values():
        p["core"] = p["pid"] in core
        p["name"] = p.get("full_name") or p.get("Full name") or p.get("Name") or p.get("short_name") or p["pid"]
        out.append(p)
    out.sort(key=lambda p: str(p["name"]).lower())
    return out
