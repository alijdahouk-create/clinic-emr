"""WeCare (ManageEngine ServiceDesk Plus; address in the settings) for Clinic EMR: VAC requests and exclusions per patient.

Signs in the way the WeCare login page does (Local Authentication, password encrypted with the server's public key,
RSA-OAEP / SHA-256), then reads with the same session the website itself uses (/api/v3). Read-only: nothing in
WeCare is ever changed.

The login is typed by the user in the EMR's 'WeCare' tab and kept in %USERPROFILE%\\ClinicEMRData\\wecare_login.bin,
encrypted with Windows DPAPI (only this Windows account on this PC can read it). It is never logged or shown.
Everything read from WeCare stays in %USERPROFILE%\\ClinicEMRData (emr.db table 'wecare' + wecare\\ for attachments).
"""
import base64, ctypes, ctypes.wintypes as wt, json, os, re, threading, time

import emr_core as E

def origin(url):
    """Only 'http(s)://server:port' of a WeCare address: a link copied from the browser often carries a page
    (…/WOListView.do, /app/itdesk/…) - signing in still works with it, but every data request would miss."""
    from urllib.parse import urlsplit
    u = urlsplit(str(url or "").strip())
    return f"{u.scheme}://{u.netloc}" if u.scheme in ("http", "https") and u.netloc else str(url or "").strip().rstrip("/")


BASE = origin(E.load_settings().get("wecare_url"))  # the clinic's WeCare address, set in the setup wizard
LOGIN_FILE = os.path.join(E.DATA_DIR, "wecare_login.bin")
FILES_DIR = os.path.join(E.DATA_DIR, "wecare")
FIELDS_FILE = os.path.join(E.DATA_DIR, "wecare_fields.json")  # field names seen in WeCare (for mapping VAC data)
STATE = {"phase": "not set up", "last_ok": None, "error": None, "requests": 0}
_lock = threading.Lock()


# ---------------------------------------------------------------- login kept encrypted with Windows DPAPI
class _Blob(ctypes.Structure):
    _fields_ = [("cbData", wt.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]


def _dpapi(data, protect):
    src = ctypes.create_string_buffer(data, len(data))
    inp, out = _Blob(len(data), ctypes.cast(src, ctypes.POINTER(ctypes.c_char))), _Blob()
    fn = ctypes.windll.crypt32.CryptProtectData if protect else ctypes.windll.crypt32.CryptUnprotectData
    if not fn(ctypes.byref(inp), None, None, None, None, 0x1, ctypes.byref(out)):  # 0x1 = no UI
        raise OSError("Windows could not " + ("protect" if protect else "read") + " the saved WeCare login")
    try:
        return ctypes.string_at(out.pbData, out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(out.pbData)


def save_login(username, password):
    blob = _dpapi(json.dumps({"u": username, "p": password}).encode("utf-8"), True)
    with open(LOGIN_FILE, "wb") as f:
        f.write(blob)


def has_login():
    return os.path.isfile(LOGIN_FILE)


def _login_data():
    with open(LOGIN_FILE, "rb") as f:
        return json.loads(_dpapi(f.read(), False).decode("utf-8"))


def forget_login():
    try:
        os.remove(LOGIN_FILE)
    except OSError:
        pass
    STATE.update(phase="not set up", last_ok=None, error=None)


# ---------------------------------------------------------------- session
class Client:
    def __init__(self):
        import requests
        self.s = requests.Session()
        self.s.headers["User-Agent"] = "Mozilla/5.0 (Clinic EMR)"
        self.ok = False

    def login(self):
        """The WeCare login page's own steps: its one-time token + public key, password encrypted, Local Authentication."""
        from cryptography.hazmat.primitives import hashes, serialization
        from cryptography.hazmat.primitives.asymmetric import padding
        if not BASE:
            raise RuntimeError("Set the WeCare address first (⚙ setup, WeCare step)")
        page = self.s.get(BASE + "/", timeout=30).text
        csrf = re.search(r'name="sdplogincsrfparam"\s+value="([^"]+)"', page)
        key = re.search(r"loadLogin\('[^']*',\s*'[^']*',\s*'[^']*',\s*'([A-Za-z0-9+/=]+)'", page)
        if not csrf or not key:
            raise RuntimeError("The WeCare login page has changed - the EMR cannot sign in until it is updated")
        pub = serialization.load_pem_public_key(
            f"-----BEGIN PUBLIC KEY-----\n{key.group(1)}\n-----END PUBLIC KEY-----".encode())
        cred = _login_data()
        enc = base64.b64encode(pub.encrypt(cred["p"].encode("utf-8"), padding.OAEP(
            mgf=padding.MGF1(hashes.SHA256()), algorithm=hashes.SHA256(), label=None))).decode()
        form = {"j_username": cred["u"], "j_password": enc, "AUTHRULE_NAME": "RememberMeLoginModule",
                "sdplogincsrfparam": csrf.group(1), "domain": "Local Authentication",
                "logonDomainName": "Local Authentication", "LDAPEnable": "false", "AdEnable": "true",
                "enableDomainDropdown": "true", "DomainCount": "0", "LocalAuth": "No", "LocalAuthWithDomain": "No",
                "dynamicUserAddition_status": "true", "localAuthEnable": "true", "loginButton": "Login"}
        # When 'Local Authentication' is picked, the page first asks WeCare which domain this local account sits in
        # (AJaxDomainServlet) and sends it along as DOMAIN_NAME - without it WeCare refuses the login
        dom = self.s.get(BASE + "/domainServlet/AJaxDomainServlet", timeout=30, params={
            "action": "searchLocalAuthDomain", "timestamp": int(time.time() * 1000), "search": cred["u"]}).text.strip()
        self.domain_answer = "none" if dom in ("", "null", "Not in Domain") else \
            "all domains" if dom == "showAllDomains" else f"{len(dom.split('|'))} domain(s)"
        if dom and dom not in ("null", "Not in Domain", "showAllDomains"):
            names = dom.split("|")
            pick = next((n for n in names if n.strip().lower() in ("not in domain", "-")), names[0]).strip()
            form.update(DomainCount=str(len(names)), dname=pick, dlabel=pick, LocalAuthWithDomain=pick,
                        DOMAIN_NAME="-" if pick == "Not in Domain" else pick)
        r = self.s.post(BASE + "/j_security_check", data=form, timeout=30, allow_redirects=True)
        if "j_security_check" in r.text and 'name="j_password"' in r.text:
            msg = re.search(r'id="errorMsg"[^>]*>.*?class="msg"[^>]*>([^<]{3,200})<', r.text, re.S) or \
                re.search(r"(Invalid[^<\"']{3,120}|incorrect[^<\"']{3,120}|locked[^<\"']{3,120})", r.text, re.I)
            raise PermissionError("WeCare refused the sign-in" + (f": {msg.group(1).strip()}" if msg else ""))
        self.ok = True

    def _csrf(self):
        tok = self.s.cookies.get("sdpcsrfcookie")
        return {"X-ZCSRF-TOKEN": f"sdpcsrfparam={tok}"} if tok else {}

    def api(self, path, input_data=None):
        """GET /api/v3/... with the website's own session (signs in again once if the session ran out)."""
        for attempt in (1, 2):
            if not self.ok:
                self.login()
            params = {"input_data": json.dumps(input_data)} if input_data is not None else None
            r = self.s.get(BASE + "/api/v3/" + path.lstrip("/"), params=params, timeout=60,
                           headers={"Accept": "application/vnd.manageengine.sdp.v3+json",
                                    "X-Requested-With": "XMLHttpRequest", **self._csrf()})
            # signed out: plain 401/403, the login page, or (WeCare's way) HTTP 400 with "AuthToken ... invalid" inside -
            # WeCare keeps one session per account, so signing in elsewhere ends this one: sign in again and retry
            if r.status_code in (401, 403) or "j_security_check" in r.text[:3000] or \
                    ('"status_code": 401' in r.text[:600] or '"status_code":401' in r.text[:600] or "AuthToken" in r.text[:600]):
                self.ok = False
                if attempt == 1:
                    continue
            try:
                return r.json()
            except ValueError:
                if attempt == 1:  # a web page instead of data: often a session WeCare ended - sign in again once
                    self.ok = False
                    continue
                title = re.search(r"<title[^>]*>([^<]{1,80})", r.text, re.I)
                raise RuntimeError(f"WeCare sent a web page instead of data ({r.status_code}"
                                   + (f", page '{title.group(1).strip()}'" if title else "")
                                   + f", address {r.url.split('?')[0]}). Check the WeCare address in ⚙ setup: "
                                   "it should be only the server, like http://server:port")
        raise PermissionError("WeCare did not accept the session")

    def download(self, url, dest):
        for attempt in (1, 2):  # sign in first (details may have come from the EMR's cache), once more if it ran out
            if not self.ok:
                self.login()
            r = self.s.get(url if url.startswith("http") else BASE + url, timeout=120, headers=self._csrf())
            if r.status_code in (400, 401, 403) or "j_security_check" in r.text[:3000]:
                self.ok = False
                if attempt == 1:
                    continue
            break
        r.raise_for_status()
        os.makedirs(os.path.dirname(dest), exist_ok=True)
        with open(dest, "wb") as f:
            f.write(r.content)
        return dest


_client = None


def client():
    global _client
    if _client is None:
        _client = Client()
    return _client


def test_login():
    """Sign in once and read one page of requests; remembers the field names WeCare uses (no patient data)."""
    with _lock:
        STATE.update(phase="signing in", error=None)
        c = client()
        c.ok = False
        try:
            c.login()
            res = c.api("requests", {"list_info": {"row_count": 5, "start_index": 1, "sort_field": "created_time",
                                                   "sort_order": "desc", "get_total_count": True}})
            reqs = res.get("requests") or []
            total = (res.get("list_info") or {}).get("total_count")
            fields = {}
            if reqs:
                one = c.api(f"requests/{reqs[0]['id']}").get("request") or {}
                fields = {"list": sorted(reqs[0].keys()), "request": sorted(one.keys()),
                          "udf": sorted((one.get("udf_fields") or {}).keys())}
                with open(FIELDS_FILE, "w", encoding="utf-8") as f:
                    json.dump(fields, f, indent=1)
            STATE.update(phase="signed in", last_ok=time.time(), requests=total or len(reqs))
            return {"ok": True, "visible_requests": total, "fields": fields,
                    "status": (res.get("response_status") or {})}
        except Exception as e:
            STATE.update(phase="sign-in failed", error=f"{type(e).__name__}: {e}"[:300])
            return {"ok": False, "error": STATE["error"]}


def status():
    return {**STATE, "has_login": has_login(), "fields_known": os.path.isfile(FIELDS_FILE)}


# ---------------------------------------------------------------- all requests -> emr.db (by Medical ID)
LABELS_FILE = os.path.join(E.DATA_DIR, "wecare_labels.json")
CORE = ["id", "subject", "status", "priority", "created_time", "last_updated_time", "due_by_time", "approval_status",
        "has_attachments", "requester", "technician", "site", "group", "template"]
MEDICAL_ID = "udf_long_29"
SYNC_MINUTES = 30
# VAC fields shown in the Vascular access tab, in this order. Several were renamed in WeCare over the years, so each
# row lists every field that has held it (the first with a value wins).
VAC_FIELDS = [
    ("Request type", ["udf_pick_2101", "udf_pick_78"]),
    ("Reason for referral", ["udf_pick_2102", "udf_multiselect_301"]),
    ("Main procedure category", ["udf_pick_5102"]),
    ("Driving force", ["udf_pick_5401", "udf_pick_5101", "udf_pick_5403"]),
    ("Requested date", ["udf_date_35"]),
    ("Requested intervention date", ["udf_date_62"]),
    ("Approved primary procedure", ["udf_pick_304", "udf_pick_43"]),
    ("Approved secondary procedure", ["udf_pick_305", "udf_pick_44"]),
    ("Approved tertiary procedure", ["udf_pick_306", "udf_pick_45"]),
    ("Other procedure", ["udf_multiselect_1801"]),
    ("Place of procedure", ["udf_pick_2103", "udf_pick_57"]),
    ("Primary operator", ["udf_pick_59"]),
    ("Was intervention done?", ["udf_pick_79"]),
    ("Real operation date", ["udf_date_80"]),
    ("Post-surgery primary procedure", ["udf_pick_71"]),
    ("Post-surgery secondary procedure", ["udf_pick_72"]),
    ("Post-surgery tertiary procedure", ["udf_pick_73"]),
    ("Procedure outcome", ["udf_pick_82"]),
    ("Complications", ["udf_pick_307"]),
    ("Procedure comment", ["udf_mline_83"]),
    ("Current primary access", ["udf_pick_68"]),
    ("Primary access function", ["udf_pick_76"]),
    ("Secondary access type", ["udf_pick_69"]),
    ("Secondary access function", ["udf_pick_77"]),
    ("Serious / critical event", ["udf_pick_3302", "udf_pick_3303", "udf_pick_3301"]),
]
EXCLUSION_FIELDS = [("Exclusion reason", ["udf_pick_3001"]), ("DVEXC 002/003 evidence", ["udf_pick_3601"])]


def _ensure(con):
    con.execute("""CREATE TABLE IF NOT EXISTS wecare_requests(id INTEGER PRIMARY KEY, pid TEXT, updated TEXT,
                   data TEXT)""")
    con.execute("CREATE INDEX IF NOT EXISTS ix_wecare_pid ON wecare_requests(pid)")
    con.execute("""CREATE TABLE IF NOT EXISTS wecare_detail(id INTEGER PRIMARY KEY, updated TEXT, data TEXT)""")


def _labels(c):
    try:
        with open(LABELS_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        pass
    meta = (c.api("requests/_metainfo").get("metainfo") or {}).get("fields") or {}
    udf = (meta.get("udf_fields") or {}).get("fields") or {}
    labels = {k: (v.get("display_name") if isinstance(v, dict) else str(v)) for k, v in udf.items()}
    with open(LABELS_FILE, "w", encoding="utf-8") as f:
        json.dump(labels, f, indent=1, ensure_ascii=False)
    return labels


def _val(v):
    """WeCare values -> text: dates / people / picks come as objects, multi-selects as lists."""
    if v is None or v == "":
        return None
    if isinstance(v, list):
        vs = [_val(x) for x in v]
        return ", ".join(x for x in vs if x) or None
    if isinstance(v, dict):
        return _val(v.get("display_value") or v.get("name") or v.get("value"))
    return str(v).strip() or None


def _ms_date(v):
    """WeCare time object -> 'YYYY-MM-DD HH:MM' (from its milliseconds value)."""
    try:
        return time.strftime("%Y-%m-%d %H:%M", time.localtime(int(v["value"]) / 1000))
    except (TypeError, KeyError, ValueError):
        return _val(v)


def sync(con):
    """Read every request visible to this account (about 30 s for 2,500) into emr.db, keyed by Medical ID."""
    _ensure(con)
    with _lock:
        STATE.update(phase="reading WeCare", error=None)
        c = client()
        try:
            labels = _labels(c)
            # multi-select and long-text fields cannot be listed (WeCare: 'Invalid Input'): they come with details()
            want = CORE + [f"udf_fields.{k}" for k in labels if not k.startswith(("udf_multiselect", "udf_mline"))]
            rows, start = [], 1
            while True:
                res = c.api("requests", {"list_info": {"row_count": 100, "start_index": start, "sort_field": "created_time",
                                                       "sort_order": "desc", "fields_required": want}})
                st = res.get("response_status") or {}
                st = st[0] if isinstance(st, list) and st else st
                if st.get("status") == "failed":
                    raise RuntimeError(f"WeCare refused the request list: {json.dumps(st.get('messages'))[:200]}")
                page = res.get("requests") or []
                rows += page
                if len(page) < 100 or not (res.get("list_info") or {}).get("has_more_rows", True):
                    break
                start += 100
            con.execute("DELETE FROM wecare_requests")
            con.executemany("INSERT OR REPLACE INTO wecare_requests VALUES(?,?,?,?)", [
                (int(r["id"]), str(_val((r.get("udf_fields") or {}).get(MEDICAL_ID)) or "").split(".")[0],
                 _ms_date(r.get("last_updated_time")), json.dumps(r, ensure_ascii=False)) for r in rows])
            con.commit()
            STATE.update(phase="signed in", last_ok=time.time(), requests=len(rows), last_sync=time.time())
            return len(rows)
        except Exception as e:
            STATE.update(phase="sync failed", error=f"{type(e).__name__}: {e}"[:300])
            raise


def _row(r):
    u = r.get("udf_fields") or {}
    pick = lambda keys: next((v for v in (_val(u.get(k)) for k in keys) if v), None)
    return {"id": int(r["id"]), "subject": r.get("subject"), "status": _val(r.get("status")),
            "priority": _val(r.get("priority")), "approval_status": _val(r.get("approval_status")),
            "created": _ms_date(r.get("created_time")), "updated": _ms_date(r.get("last_updated_time")),
            "due": _ms_date(r.get("due_by_time")), "requester": _val(r.get("requester")),
            "technician": _val(r.get("technician")), "site": _val(r.get("site")),
            "has_attachments": bool(r.get("has_attachments")),
            "vac": [(lab, v) for lab, keys in VAC_FIELDS for v in [pick(keys)] if v],
            "exclusion": [(lab, v) for lab, keys in EXCLUSION_FIELDS for v in [pick(keys)] if v],
            "url": f"{BASE}/WorkOrder.do?woMode=viewWO&woID={r['id']}"}


def for_patient(con, pid):
    _ensure(con)
    rows = [_row(json.loads(d)) for (d,) in con.execute("SELECT data FROM wecare_requests WHERE pid=?", (pid,))]
    return sorted(rows, key=lambda x: x["created"] or "", reverse=True)


def all_rows(con):
    """Every synced request in a light form, for the clinic-wide WeCare worklist (newest first)."""
    _ensure(con)
    out = []
    for pid, d in con.execute("SELECT pid, data FROM wecare_requests"):
        r = json.loads(d)
        u = r.get("udf_fields") or {}
        x = _row(r)
        g = dict(x["vac"])
        out.append({"id": x["id"], "pid": pid, "name": " ".join(v for v in (_val(u.get("udf_sline_27")), _val(u.get("udf_sline_28"))) if v),
                    "created": x["created"], "updated": x["updated"], "subject": x["subject"], "status": x["status"],
                    "type": g.get("Request type"), "reason": g.get("Reason for referral"),
                    "approved": g.get("Approved primary procedure"), "done": g.get("Was intervention done?"),
                    "exclusion": dict(x["exclusion"]).get("Exclusion reason"), "requester": x["requester"],
                    "site": x["site"], "files": x["has_attachments"], "vac": x["vac"], "exclusion_fields": x["exclusion"]})
    return sorted(out, key=lambda x: x["created"] or "", reverse=True)


def details(con, rid):
    """Description, approvals, notes and attachments of one request (kept until the request changes in WeCare)."""
    _ensure(con)
    upd = (con.execute("SELECT updated FROM wecare_requests WHERE id=?", (rid,)).fetchone() or [None])[0]
    have = con.execute("SELECT updated, data FROM wecare_detail WHERE id=?", (rid,)).fetchone()
    if have and have[0] == upd:
        cached = json.loads(have[1])
        if "timeline" in cached:  # kept copies from before the timeline existed are read again once
            return cached
    c = client()
    req = c.api(f"requests/{rid}").get("request") or {}
    full = _row(req) if req.get("id") else {}  # all fields, incl. the multi-select / long-text ones the list lacks
    out = {"vac": full.get("vac", []), "exclusion": full.get("exclusion", []),
           "description": req.get("description"), "resolution": _val((req.get("resolution") or {}).get("content")),
           "attachments": [{"id": a.get("id"), "name": a.get("name"), "size": _val(a.get("size")),
                            "url": a.get("content_url")} for a in (req.get("attachments") or [])],
           "approvals": [], "notes": []}
    try:  # approval levels -> each approval: who, status, when, comment
        for lvl in c.api(f"requests/{rid}/approval_levels").get("approval_levels") or []:
            for a in c.api(f"requests/{rid}/approval_levels/{lvl['id']}/approvals").get("approvals") or []:
                out["approvals"].append({"level": lvl.get("level"), "approver": _val(a.get("approver")),
                                         "status": _val(a.get("status")), "sent": _ms_date(a.get("sent_on")),
                                         "acted": _ms_date(a.get("action_taken_on")), "comment": a.get("comments")})
    except Exception as e:
        out["approvals_error"] = str(e)[:200]
    try:
        for n in c.api(f"requests/{rid}/notes").get("notes") or []:
            out["notes"].append({"by": _val(n.get("created_by")), "when": _ms_date(n.get("created_time")),
                                 "text": n.get("description")})
    except Exception as e:
        out["notes_error"] = str(e)[:200]
    try:  # the request's history: approvals are status changes ('Approved'), approved procedures being set, files added
        out["timeline"] = timeline(c.api(f"requests/{rid}/history").get("history") or [])
    except Exception as e:
        out["timeline"], out["timeline_error"] = [], str(e)[:200]
    con.execute("INSERT OR REPLACE INTO wecare_detail VALUES(?,?,?)", (rid, upd, json.dumps(out, ensure_ascii=False)))
    con.commit()
    return out


# history fields that are only bookkeeping - not shown in the timeline
_NOISE = re.compile(r"isread|time of technician|from host|technician auto|first response|due by|sla|response due|"
                    r"resolved time|completed time|responded", re.I)


def timeline(hist):
    """WeCare history -> [{when, by, site, what, note, changes:[(field, before, after)], approval}] oldest first.
    'approval' marks a step that approved something: status set to Approved, or an approved procedure filled in."""
    out = []
    for it in hist:
        op = it.get("operation_name") or ""
        if op in ("Seen", "Read"):
            continue
        ct = it.get("client_time") or {}
        when = f"{(ct.get('date') or '').replace('.', '-')} {ct.get('time') or ''}".strip()
        by = it.get("by") or {}
        site = ((by.get("department") or {}).get("site") or {}).get("name")
        note = it.get("description")
        note = None if note in (None, "null", "") else re.sub(r"<[^>]+>", " ", str(note)).strip()
        ch = []
        for d in it.get("diff") or []:
            fld = str(d.get("field") or "").rstrip(":").strip()
            if not fld or _NOISE.search(fld):
                continue
            pv, cv = (None if v in (None, "null", "") else re.sub(r"<[^>]+>", " ", str(v)).strip()[:300]
                      for v in (d.get("previous_value"), d.get("current_value")))
            if pv != cv:
                ch.append((fld, pv, cv))
        if op == "Updated" and not ch and not note:
            continue
        approval = any((f == "Status" and a and re.search(r"approv", a, re.I)) or
                       (re.search(r"approved .*procedure", f, re.I) and a and not re.search(r"not-?auth", a, re.I))
                       for f, _, a in ch)
        out.append({"when": when, "by": by.get("name"), "site": site, "what": op, "note": note,
                    "changes": ch, "approval": approval})
    return sorted(out, key=lambda x: x["when"])


def docs_dirs():
    """Where WeCare documents are kept: ONE copy, in the shared viewer folder (so the other TMs' viewer opens them
    too); this PC's own folder only when the share cannot be reached, and for files downloaded before."""
    out = []
    pub = E.load_settings().get("publish_dir")
    if pub and os.path.isdir(pub):
        out.append(os.path.join(pub, "data", "wecare"))
    out.append(FILES_DIR)
    return out


def find_doc(rid, aid):
    for base in docs_dirs():
        folder = os.path.join(base, str(rid))
        if os.path.isdir(folder):
            hit = next((f for f in os.listdir(folder) if f.startswith(f"{aid}_")), None)
            if hit:
                return os.path.join(folder, hit)
    return None


def attachment(con, rid, aid):
    """One attachment as a file: an existing copy if there is one, else downloaded once into the shared folder."""
    found = find_doc(rid, aid)
    if found:
        return found
    d = details(con, rid)
    a = next((x for x in d["attachments"] if str(x["id"]) == str(aid)), None)
    if not a:
        raise FileNotFoundError("no such attachment")
    name = re.sub(r'[\\/:*?"<>|]', "_", a["name"] or f"{aid}")
    dest = os.path.join(docs_dirs()[0], str(rid), f"{aid}_{name}")
    client().download(a["url"] or f"/api/v3/requests/{rid}/attachments/{aid}/download", dest)
    return dest


DOCS = {"phase": "idle", "done": 0, "total": 0, "files": 0, "error": None}


def _in_hours(hours):
    a, b = hours
    h = time.localtime().tm_hour
    return a <= h < b if a < b else (h >= a or h < b)


def prefetch_docs(con, active=(), stop=lambda: False, on_batch=None, pause=1.0):
    """Every request's details and attachments, saved locally (active patients first, newest first). Resumable:
    files already here are skipped. on_batch() is called every 100 requests (to republish the shared copy)."""
    _ensure(con)
    have = {r[0] for r in con.execute("SELECT id FROM wecare_detail")}
    rows = []
    for rid, pid, upd, d in con.execute("SELECT id, pid, updated, data FROM wecare_requests"):
        if json.loads(d).get("has_attachments"):
            rows.append((pid not in active, -(rid), rid))
    rows.sort()
    DOCS.update(phase="downloading WeCare documents", total=len(rows), done=0, error=None)
    for i, (_, _, rid) in enumerate(rows):
        if stop():
            break
        try:
            det = details(con, rid)
            for a in det.get("attachments") or []:
                if not find_doc(rid, a["id"]):
                    attachment(con, rid, a["id"])
                    DOCS["files"] += 1
                    time.sleep(pause)
        except Exception as e:
            DOCS["error"] = f"#{rid}: {type(e).__name__}: {e}"[:200]
        DOCS["done"] = i + 1
        if on_batch and (i + 1) % 100 == 0:
            on_batch()
        if rid not in have:
            time.sleep(pause)
    DOCS["phase"] = "idle"
    if on_batch:
        on_batch()


def docs_loop(db, active_pids, on_batch):
    """In the EMR service: download WeCare documents during the configured hours (by default overnight)."""
    time.sleep(120)
    while True:
        s = E.load_settings()
        if has_login() and s.get("wecare_docs", True) and _in_hours(s.get("wecare_docs_hours") or [19, 7]):
            try:
                prefetch_docs(db(), active=active_pids(), on_batch=on_batch,
                              stop=lambda: not _in_hours(E.load_settings().get("wecare_docs_hours") or [19, 7]))
            except Exception as e:
                DOCS.update(phase="idle", error=str(e)[:200])
            time.sleep(3600)  # after a full pass: only new / changed requests remain, checked hourly at night
        else:
            time.sleep(600)


def auto_loop(db):
    """In the EMR service: re-read WeCare every 30 minutes while a login is saved."""
    time.sleep(60)
    while True:
        if has_login():
            try:
                sync(db())
            except Exception:
                pass
        time.sleep(SYNC_MINUTES * 60)
