"""Clinic EMR - always-on patient chart built from the TMs Shared Folder.

  pythonw clinic_emr.py --service   runs in the background (started at Windows logon by install.py):
                                    scans the share every few minutes and serves the chart on 127.0.0.1
  pythonw clinic_emr.py             opens the chart window (starts the background part first if needed)

Nothing is uploaded anywhere: the server only listens on this PC (127.0.0.1) and needs the token that
only the launcher knows. Files are read straight from the share, never copied or changed.
"""
import html, json, mimetypes, os, re, secrets, subprocess, sys, threading, time, urllib.request, webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

import wecare
import emr_core as E
import meds
import review


def _has_table(con, name):
    return bool(con.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone())


def chart_fixed(con, pid):
    """The patient's chart with the fixes made in Data review applied (hidden / corrected entries)."""
    c = E.chart(con, pid)
    ovs = review.load(con, pid)
    review.apply(c, ovs)
    return c, ovs

HERE = os.path.dirname(os.path.abspath(__file__))
PAGE = os.path.join(HERE, "emr.html")
alborg = None  # the Al Borg module once loaded (load_alborg)
BLOCKED = ""  # the author's message when this clinic is switched off (control.py)


def alborg_unlock_key():
    """The Al Borg unlock key for this PC: the one the author's Control panel sealed to it, or the one inside a
    pasted activation code. '' when Al Borg is not activated here."""
    import control, license
    k = control.alborg_key()
    if k:
        return k
    s = E.load_settings()
    return license.code_key(s.get("alborg_code")) if license.allowed(s) else ""


def alborg_authorized():
    """True when this PC is allowed to use Al Borg: switched on from the author's Control panel, or a valid pasted
    activation code (the owner's own copy runs Al Borg from source and needs no unlock key)."""
    import control, license
    return (not VIEWER) and (bool(control.alborg_key()) or license.allowed(E.load_settings()))


def kpi_authorized():
    """True when this PC may see the clinic KPI tab: the owner's own copy, or a PC the author switched KPI on for
    from the Control panel (its own switch - hidden on every clinic PC until then)."""
    import control, license
    return (not VIEWER) and (control.kpi_on() or license.allowed(E.load_settings()))


def analytics_authorized():
    """True when this PC may see the house-wide HDF / BP analytics tabs: the owner's own copy, or a PC the
    author switched on from the Control panel. The per-patient HDF / BP panels are not gated - everyone gets
    those; only the clinic-wide holistic views need this."""
    import control, license
    return (not VIEWER) and (control.analytics_on() or license.allowed(E.load_settings()))


def load_alborg():
    """Al Borg: the source copy on the owner's PC, or else the encrypted add-on inside the signed package, unlocked
    with the key the author's Control panel sealed to this PC (or a pasted code). False when not available here."""
    global alborg
    if alborg is not None:
        return True
    try:
        import alborg as m
    except ImportError:
        import license
        key = alborg_unlock_key()
        d = license.unlock_addon(HERE, os.path.join(E.DATA_DIR, "alborg_addon"), key) if key else ""
        if not d:
            return False
        if d not in sys.path:
            sys.path.insert(0, d)
        import alborg as m
        if not m.fetch_script(E.load_settings()["alborg_fetcher"]):
            E.save_settings(alborg_fetcher=os.path.join(d, "alborg_fetch"))
    alborg = m
    return True
SERVER_INFO = os.path.join(E.DATA_DIR, "server.json")
LOG = os.path.join(E.DATA_DIR, "service.log")
PLIST = os.path.join(E.DATA_DIR, "patients.json")  # last census, shown instantly while a fresh one is built
# CLINIC_EMR_VIEWER=1: the view-only copy other TMs run from the TMs share (viewer.py) - its own port, no scanning,
# no WeCare / Al Borg, every change refused
VIEWER = os.environ.get("CLINIC_EMR_VIEWER") == "1"
# a second clinic on the same PC gets its own port (and data folder) from instance.json - see emr_core.INSTANCE
PORT = int(os.environ.get("CLINIC_EMR_PORT") or (0 if VIEWER else E.INSTANCE.get("port") or 0) or (8791 if VIEWER else 8790))


def _fp(s):
    """6-character fingerprint of a key, for the log (cannot be turned back into the key)."""
    import hashlib
    return hashlib.sha256((s or "").encode()).hexdigest()[:6] if s else "-"


def stable_token():
    """One access key for this PC, kept across restarts, so an open window keeps working after an update."""
    p = os.path.join(E.DATA_DIR, "token.txt")
    try:
        with open(p, encoding="utf-8") as f:
            t = f.read().strip()
        if len(t) >= 24:
            return t
    except OSError:
        pass
    t = secrets.token_urlsafe(24)
    try:
        with open(p, "x", encoding="utf-8") as f:  # 'x': if another process just made one, keep theirs
            f.write(t)
    except FileExistsError:
        with open(p, encoding="utf-8") as f:
            return f.read().strip()
    return t


class App:
    token = stable_token()
    scanner = E.Scanner()
    local = threading.local()
    plist = (None, [])  # (version, list)
    _an_lock = threading.Lock()  # clinic-wide HDF/BP: per-month cache {month: patients}, rebuilt when data changes
    _an, _an_ver, _an_months = {}, None, None
    _sc_lock = threading.Lock()  # clinic score card: {month: result}, rebuilt when data changes
    _sc, _sc_ver, _sc_months = {}, None, None
    _act = {}  # KPI tab Action view: {month: actions.build() result}, cleared with the score card
    plock = threading.Lock()

    @classmethod
    def db(cls):
        if not getattr(cls.local, "con", None):
            cls.local.con = E.connect()
        return cls.local.con

    shown_version = 0     # what the window sees; follows the scanner at most once a minute
    shown_at = 0.0
    refreshing = False

    @classmethod
    def changed(cls):
        """A fix was saved: Quality and the census are recalculated on the next request."""
        cls.scanner.version += 1
        cls.shown_at = 0

    @classmethod
    def view_version(cls):
        """While the first scan bumps the version every few seconds, rebuilding the census each time would keep
        the server busy; the window is moved to the newest data at most once a minute instead."""
        if cls.scanner.version != cls.shown_version and time.time() - cls.shown_at > 60:
            cls.shown_version, cls.shown_at = cls.scanner.version, time.time()
        return cls.shown_version

    @classmethod
    def patients(cls):
        v = cls.view_version()
        with cls.plock:
            if cls.plist[0] is None:  # just started: the list saved last time shows at once
                try:
                    with open(PLIST, encoding="utf-8") as f:
                        cls.plist = (-1, json.load(f))
                except (OSError, ValueError):
                    cls.plist = (-1, [])
            if cls.plist[0] != v and not cls.refreshing:  # rebuild in the background, serve the current list
                cls.refreshing = True

                def work():
                    try:
                        con = E.connect()
                        lst = E.patient_list(con)
                        con.close()
                        cls.plist = (v, lst)
                        with open(PLIST, "w", encoding="utf-8") as f:
                            json.dump(lst, f, default=str, ensure_ascii=False)
                    finally:
                        cls.refreshing = False
                threading.Thread(target=work, daemon=True).start()
            return cls.plist[1]


def docx_html(path):
    import docx
    d = docx.Document(path)
    out = []
    body = d.element.body
    for el in body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            t = "".join(n.text or "" for n in el.iter() if n.tag.endswith("}t"))
            if t.strip():
                out.append(f"<p>{html.escape(t)}</p>")
        elif tag == "tbl":
            rows = []
            for tr in el.iter():
                if tr.tag.endswith("}tr"):
                    cells = []
                    for tc in tr:
                        if tc.tag.endswith("}tc"):
                            cells.append(html.escape(" ".join(n.text or "" for n in tc.iter() if n.tag.endswith("}t"))))
                    rows.append("<tr>" + "".join(f"<td>{c}</td>" for c in cells) + "</tr>")
            out.append("<table>" + "".join(rows) + "</table>")
    return "".join(out) or "<p><i>No text in this document.</i></p>"


def sheet_html(path, ext):
    parts = []
    for name, rows in E.read_sheets(path, ext, max_rows=400):
        body = []
        for r in rows:
            if any(c is not None for c in r):
                cells = [html.escape(str(E.clean(c) if E.clean(c) is not None else "")) for c in r[:40]]
                body.append("<tr>" + "".join(f"<td>{c}</td>" for c in cells) + "</tr>")
        if body:
            parts.append(f"<h3>{html.escape(name)}</h3><table>{''.join(body)}</table>")
    return "".join(parts) or "<p><i>Empty workbook.</i></p>"


PREVIEW_CSS = """<style>body{font:13px/1.5 'Segoe UI',sans-serif;margin:18px;color:#1b2430;background:#fff}
table{border-collapse:collapse;margin:8px 0}td{border:1px solid #d5dbe3;padding:3px 7px;vertical-align:top}
h3{margin:16px 0 4px;font-size:14px;color:#2e5a88}pre{white-space:pre-wrap;font:12px Consolas,monospace}
@media (prefers-color-scheme:dark){body{background:#151b23;color:#dde3ea}td{border-color:#2c3644}}</style>"""


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def send(self, code, body, ctype="application/json", headers=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, default=str, ensure_ascii=False).encode()
        elif isinstance(body, str):
            body = body.encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def authed(self):
        if secrets.compare_digest(self.headers.get("X-Token", ""), App.token):
            return True
        for part in (self.headers.get("Cookie") or "").split(";"):
            k, _, v = part.strip().partition("=")
            if k == "emr" and secrets.compare_digest(v, App.token):
                return True
        # the program window (Clinic EMR.exe) carries the key in its user agent on every request, so whatever its page
        # has stored (an old key in storage / cookie) it is always let in
        ua = self.headers.get("User-Agent") or ""
        m = re.search(r"ClinicEMR-Window/([A-Za-z0-9_\-]+)", ua)
        if m and secrets.compare_digest(m.group(1), App.token):
            return True
        # what was sent (never the key itself) - so a 'Window is out of date' can be traced in service.log
        sent = self.headers.get("X-Token", "")
        print(f"{time.strftime('%Y-%m-%d %H:%M:%S')} refused {self.command} {urlparse(self.path).path}: key "
              f"{'missing' if not sent else 'undefined' if sent in ('undefined', 'null') else f'wrong ({len(sent)} chars)'}"
              f", cookie {'yes' if 'emr=' in (self.headers.get('Cookie') or '') else 'no'}, "
              f"client {'Clinic EMR window (wrong key in agent)' if m else 'EMR window, old build' if 'Edg/' in ua else 'browser / other'}"
              # short fingerprints (not the keys): which key each side holds
              f", fp service {_fp(App.token)} header {_fp(sent)} agent {_fp(m.group(1)) if m else '-'}"
              f" pid {os.getpid()}", flush=True)
        return False

    def file_row(self, q):
        try:
            fid = int(q.get("id", ["0"])[0])
        except ValueError:
            return None
        return App.db().execute("SELECT path, ext FROM files WHERE id=?", (fid,)).fetchone()

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        if u.path in ("/", "/index.html"):
            with open(PAGE, "rb") as f:
                return self.send(200, f.read(), "text/html; charset=utf-8")
        if u.path == "/api/hello":
            return self.send(200, {"app": "clinic-emr"})
        if u.path == "/favicon.ico":  # the window asks for a tab icon without the key: nothing to protect
            return self.send(204, b"", "image/x-icon")
        if not self.authed():
            return self.send(403, {"error": "forbidden"})
        if BLOCKED and u.path not in ("/api/status", "/api/about"):
            return self.send(423, {"error": BLOCKED, "blocked": BLOCKED})
        if u.path == "/api/status":
            # the window reloads when either the data or the rebuilt census changes
            st = dict(App.scanner.state, version=f"{App.view_version()}.{App.plist[0]}")
            st["settings"] = E.load_settings()
            st["viewer"] = VIEWER
            st["blocked"] = BLOCKED
            if BLOCKED:  # waiting for the author's first-use approval: what the request screen shows
                import checkin, control, socket
                if control.pending():
                    st["pending"] = {"install_id": E.install_id()[:12], "host": socket.gethostname(),
                                     "clinic_name": E.load_settings().get("clinic_name") or "",
                                     "sent": checkin.state.get("sent"), "result": checkin.state.get("result") or ""}
            import license
            st["alborg_allowed"] = alborg_authorized()
            st["setup_needed"] = (not VIEWER) and not E.load_settings().get("setup_done")
            if VIEWER:
                try:
                    with open(os.path.join(E.DATA_DIR, "manifest.json"), encoding="utf-8") as f:
                        st["published"] = json.load(f).get("published")
                except (OSError, ValueError):
                    st["published"] = None
                st["phase"], st["last_end"] = "idle", st.get("last_end") or time.time()
            else:
                try:
                    import publish
                    st["publish"] = publish.STATE
                except Exception:
                    pass
            return self.send(200, st)
        if u.path == "/api/patients":
            return self.send(200, {"version": App.view_version(), "patients": App.patients(), "targets": E.LAB_TARGETS})
        if u.path == "/api/about":  # who made this copy, which version, is it unchanged (author's digital signature)
            import release_check
            if not hasattr(App, "about"):
                App.about = release_check.check()
            import updater
            return self.send(200, {**App.about, "update": {**updater.state, "auto": True},
                                   "analytics": analytics_authorized(), "kpi": kpi_authorized()})
        if u.path == "/api/scorecard/exclusions":  # KPI tab, Exclusions view: logs, changes, history, EMR-added ones
            if not kpi_authorized():
                return self.send(403, {"error": "The KPI tab is not enabled on this PC"})
            import scorecard as SC
            month = (q.get("month") or [""])[0]
            return self.send(200, SC.exclusion_history(App.db(), month))
        if u.path in ("/api/scorecard", "/api/scorecard/trend"):  # monthly MOH / DSQI / Interstellar KPIs (gated)
            if not kpi_authorized():
                return self.send(403, {"error": "The KPI tab is not enabled on this PC"})
            import scorecard as SC
            with App._sc_lock:
                ver = App.view_version()
                if App._sc_ver != ver:
                    App._sc, App._sc_ver, App._sc_months, App._act = {}, ver, None, {}
                if App._sc_months is None:
                    App._sc_months = SC.months(App.db(), 12)
                months = App._sc_months
                if u.path.endswith("trend"):  # summaries of the last N months (each month computed once)
                    n = min(12, int((q.get("n") or ["6"])[0]))
                    for m in months[:n]:
                        if m not in App._sc:
                            App._sc[m] = SC.compute(App.db(), m)
                    return self.send(200, {"months": [SC.summary(App._sc[m]) for m in months[:n]]})
                month = (q.get("month") or [""])[0]
                if month not in months:
                    month = months[0] if months else ""
                if month and month not in App._sc:
                    App._sc[month] = SC.compute(App.db(), month)
                res = App._sc.get(month) or {"month": month, "kpis": []}
            return self.send(200, {**res, "months": months})
        if u.path == "/api/scorecard/extract":  # the month as a score card Excel, saved in Documents and opened
            if not kpi_authorized():
                return self.send(403, {"error": "The KPI tab is not enabled on this PC"})
            import scorecard as SC
            with App._sc_lock:
                month = (q.get("month") or [""])[0]
                res = SC.compute(App.db(), month)
                if not res.get("kpis"):
                    return self.send(400, {"error": "No score card data for this month."})
                folder = os.path.join(os.path.expanduser("~"), "Documents", "Clinic EMR exports")
                os.makedirs(folder, exist_ok=True)
                path = os.path.join(folder, f"Score card {month} {time.strftime('%Y-%m-%d %H%M%S')}.xlsx")
                SC.export_xlsx(App.db(), res, path)
            try:
                os.startfile(path)
            except OSError:
                pass
            return self.send(200, {"path": path})
        if u.path == "/api/missed":  # scheduled dialysis days without a session (Swidi DB shift), active patients
            days = max(7, min(120, int((q.get("days") or ["28"])[0] or 28)))
            return self.send(200, E.missed_sessions(App.db(), days))
        if u.path == "/api/scorecard/actions":  # KPI tab Action view, Home tile, chart review badge (gated)
            if not kpi_authorized():
                return self.send(403, {"error": "The KPI tab is not enabled on this PC"})
            import scorecard as SC
            import actions as AC
            with App._sc_lock:
                ver = App.view_version()
                if App._sc_ver != ver:
                    App._sc, App._sc_ver, App._sc_months, App._act = {}, ver, None, {}
                if App._sc_months is None:
                    App._sc_months = SC.months(App.db(), 12)
                months = App._sc_months
                cur = time.strftime("%Y-%m")
                month = (q.get("month") or [""])[0]
                if (q.get("home") or [""])[0]:  # Home tile: this month once its lab week has started, else the newest one
                    month = cur if cur in months else (months[0] if months else cur)
                if not re.fullmatch(r"\d{4}-\d{2}", month or "") or month > cur:
                    month = cur

                def get(m):
                    if m not in App._sc or m not in SC.LAST:
                        App._sc[m] = SC.compute(App.db(), m)
                    return App._sc[m]
                if month not in App._act:
                    App._act[month] = AC.build(App.db(), month, get)
                res = App._act[month]
            pid = (q.get("pid") or [""])[0]
            if pid:  # the patient chart's review badge
                return self.send(200, {"month": month, "items": next((x["items"] for x in res["prompts"] if x["pid"] == pid), [])})
            if (q.get("home") or [""])[0]:
                return self.send(200, {"month": month, "at_risk": res["at_risk"]})
            return self.send(200, {**res, "months": sorted(set(months) | {cur}, reverse=True)})
        if u.path == "/api/analytics/fluid":  # HDF tab: composite fluid balance of the KPI population (gated)
            if not analytics_authorized():
                return self.send(403, {"error": "The clinic-wide analytics are not enabled on this PC"})
            import scorecard as SC
            month = (q.get("month") or [""])[0]
            if not re.fullmatch(r"\d{4}-\d{2}", month or ""):
                return self.send(400, {"error": "month"})
            with App._sc_lock:  # the same population the KPI tab uses (Swidi DB, > 90 days, lab-week labs)
                ver = App.view_version()
                if App._sc_ver != ver:
                    App._sc, App._sc_ver, App._sc_months, App._act = {}, ver, None, {}
                if month not in App._sc or month not in SC.LAST:
                    App._sc[month] = SC.compute(App.db(), month)
                res, inn = App._sc[month], SC.LAST.get(month) or {}
            import analytics as A
            pop, lw = inn.get("pop") or {}, inn.get("lw_pids") or set()
            rows = [{"pid": p, "name": P["name"], "days": P["days"], **A.patient_fluid(P.get("sessions") or [])}
                    for p, P in pop.items() if P["days"] > 90 and p in lw]
            return self.send(200, {"month": month, "lab_week": res.get("lab_week"), "rows": rows})
        if u.path in ("/api/analytics/hdf", "/api/analytics/bp"):
            if not analytics_authorized():
                return self.send(403, {"error": "The clinic-wide analytics are not enabled on this PC"})
            import analytics as A
            fn = A.clinic_hdf if u.path.endswith("hdf") else A.clinic_bp
            with App._an_lock:                                # one build at a time; others wait and reuse it
                ver = App.view_version()
                if getattr(App, "_an_ver", None) != ver:      # data changed -> drop the cached months
                    App._an, App._an_ver, App._an_months = {}, ver, None
                if App._an_months is None:
                    App._an_months = E.clinic_months(App.db())
                months = App._an_months
                bp = u.path.endswith("bp")
                key = "map_post" if bp else "tcv"
                readings = lambda P: sum(1 for p in P for s in p["sessions"] if s["m"].get(key) is not None)

                def load(m):
                    if m not in App._an:                      # Swidi-active patients, this month's sessions only
                        App._an[m] = E.clinic_analytics(App.db(), m) if m else []
                    return App._an[m]
                month = (q.get("month") or [""])[0]
                if month not in months:
                    # no month chosen: the newest month that has readings (a new month may only have a sheet without
                    # BP yet, e.g. the 'HDF eligibility' list - its sessions have no blood pressure or weights)
                    month = next((m for m in months[:3] if readings(load(m))), months[0] if months else "")
                pts = load(month)
            return self.send(200, {**fn(pts), "month": month, "months": months, "readings": readings(pts)})
        if u.path == "/api/sources":  # Files & folders panel: every outside file / folder, found or not
            import sources
            return self.send(200, {"sources": sources.sources()})
        if u.path == "/api/setup":  # setup wizard: the clinic's current answers
            import setup_wizard
            return self.send(200, setup_wizard.current())
        if u.path == "/api/wecare":  # WeCare tab: is a login saved, did the last sign-in work
            return self.send(200, {**wecare.status(), "docs": wecare.DOCS})
        if u.path == "/api/wecare/due":  # WeCare updates due for the active N7 exclusions (reminders.py)
            import reminders
            ver = (App.view_version(), time.strftime("%Y-%m-%d"), wecare.STATE.get("last_sync"))
            if getattr(App, "_due", (None,))[0] != ver:
                App._due = (ver, reminders.build(App.db()))
            return self.send(200, App._due[1])
        if u.path == "/api/wecare/list":  # the clinic-wide WeCare worklist (all synced requests, light form)
            return self.send(200, wecare.all_rows(App.db()))
        if u.path == "/api/wecare/request":  # one request's approvals, notes, attachments (fetched once, then kept)
            try:
                return self.send(200, wecare.details(App.db(), int((q.get("id") or ["0"])[0])))
            except Exception as e:
                return self.send(502, {"error": f"WeCare: {type(e).__name__}: {e}"[:300]})
        if u.path == "/api/wecare/file":  # an attachment, downloaded once into %USERPROFILE%\ClinicEMRData\wecare
            try:
                if VIEWER:  # only documents the main PC already downloaded (published with the data)
                    rid, aid = (q.get("rid") or ["0"])[0], (q.get("aid") or [""])[0]
                    folder = os.path.join(wecare.FILES_DIR, str(int(rid)))
                    hit = next((f for f in (os.listdir(folder) if os.path.isdir(folder) else []) if f.startswith(f"{aid}_")), None)
                    if not hit:
                        raise FileNotFoundError("not opened on the main PC yet - open it in WeCare")
                    path = os.path.join(folder, hit)
                else:
                    path = wecare.attachment(App.db(), int((q.get("rid") or ["0"])[0]), (q.get("aid") or [""])[0])
                with open(path, "rb") as fh:
                    data = fh.read()
            except Exception as e:
                return self.send(404, {"error": f"{type(e).__name__}: {e}"[:300]})
            return self.send(200, data, mimetypes.guess_type(path)[0] or "application/octet-stream",
                             {"Content-Disposition": "inline"})
        if u.path == "/api/alborg" and alborg is None:
            return self.send(404, {"error": "Al Borg is not activated for this clinic"})
        if u.path == "/api/alborg" and not alborg_authorized():
            return self.send(403, {"error": "Al Borg is not activated for this clinic"})
        if u.path == "/api/alborg":  # Al Borg labs tab: output folder, last fetch, log
            st = alborg.status()
            # the fetcher takes the same Swidi DB master list (Status = Active) the census is built from
            st["patients"]["active_now"] = sum(1 for p in App.patients() if p.get("mstatus") == "Active")
            return self.send(200, st)
        if u.path == "/api/patient":
            pid = (q.get("id") or [""])[0]
            if not E.ID_RE.fullmatch(pid):
                return self.send(400, {"error": "bad id"})
            con = App.db()
            c, ovs = chart_fixed(con, pid)
            names = dict(con.execute("SELECT raw, generic FROM drug_names").fetchall()) if _has_table(con, "drug_names") else {}
            c["issues"] = review.issues(c, ovs, lambda m: names.get(m) or meds.clean_name(m)[0])
            try:
                c["dictionary"] = E.load_dictionary()
            except Exception:
                c["dictionary"] = []
            c["reviewed"] = review.flow_reviewed(con, pid=pid).get(pid, {})
            try:  # WeCare requests by Medical ID (synced every 30 min): Vascular access + Exclusions tabs
                c["wecare"] = wecare.for_patient(con, pid)
            except Exception:
                c["wecare"] = []
            return self.send(200, {"version": App.scanner.version, **c})
        if u.path == "/api/reviewed":  # census: which patients' flow sheet was ticked as reviewed for a month
            month = (q.get("month") or [""])[0]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                return self.send(400, {"error": "bad month"})
            return self.send(200, {p: m[month] for p, m in review.flow_reviewed(App.db(), month=month).items()})
        if u.path == "/api/meds":
            pid = (q.get("id") or [""])[0]
            if not E.ID_RE.fullmatch(pid):
                return self.send(400, {"error": "bad id"})
            con = App.db()
            c, _ = chart_fixed(con, pid)
            home, hd = c["home_meds"]["items"], c["hd_meds"]["items"]
            drugs, alerts = meds.interactions(con, [m["med"] for m in home + hd], online=True)
            online = not meds.STATUS["offline"]
            rx = [dict(id=i, created=cr, **json.loads(d)) for i, cr, d in con.execute(
                "SELECT id, created, data FROM prescriptions WHERE pid=? ORDER BY id DESC", (pid,))]
            return self.send(200, {"drugs": drugs, "alerts": alerts, "reviews": meds.reviews(home, hd, c["labs"], drugs),
                                   "rx": rx, "online": online, "clinic": E.load_settings().get("clinic_name")})
        if u.path == "/api/sources":
            rows = App.db().execute(
                """SELECT id, path, status, kinds, nrec, extract_date, err FROM files
                   WHERE status='error' OR nrec>0 ORDER BY extract_date DESC LIMIT 3000""").fetchall()
            return self.send(200, [dict(zip(("fid", "path", "status", "kinds", "nrec", "asof", "err"), r)) for r in rows])
        if u.path in ("/api/file", "/api/view"):
            row = self.file_row(q)
            if not row:
                return self.send(404, {"error": "not indexed"})
            path, ext = row
            try:
                if u.path == "/api/view" and ext in (".docx", ".xlsx", ".xlsm", ".xls", ".csv", ".txt"):
                    if ext == ".docx":
                        body = docx_html(path)
                    elif ext == ".txt":
                        with open(path, "rb") as f:
                            body = "<pre>" + html.escape(f.read(400000).decode("utf-8", "replace")) + "</pre>"
                    else:
                        body = sheet_html(path, ext)
                    return self.send(200, f"<!doctype html><meta charset=utf-8>{PREVIEW_CSS}{body}", "text/html; charset=utf-8")
                with open(path, "rb") as f:
                    data = f.read()
            except FileNotFoundError:
                return self.send(404, {"error": "the file was moved or deleted - it drops out on the next scan"})
            except Exception as e:
                return self.send(500, {"error": f"{type(e).__name__}: {e}"})
            ctype = mimetypes.guess_type(path)[0] or "application/octet-stream"
            return self.send(200, data, ctype, {"Content-Disposition": "inline"})
        self.send(404, {"error": "not found"})

    def do_POST(self):
        u = urlparse(self.path)
        if not self.authed():
            return self.send(403, {"error": "forbidden"})
        n = int(self.headers.get("Content-Length") or 0)
        body = json.loads(self.rfile.read(n) or b"{}")
        if BLOCKED and u.path == "/api/request":  # not approved yet: name this PC and send the request now
            import checkin, control
            if not control.pending():
                return self.send(423, {"error": BLOCKED, "blocked": BLOCKED})
            name = str(body.get("clinic_name") or "").strip()[:80]
            if name:
                E.save_settings(clinic_name=name)
            ok = checkin.send_once()
            return self.send(200, {"ok": ok, "result": checkin.state.get("result"), "sent": checkin.state.get("sent")})
        if BLOCKED and u.path != "/api/update":
            return self.send(423, {"error": BLOCKED, "blocked": BLOCKED})
        if VIEWER and u.path not in ("/api/session", "/api/rxcheck"):
            return self.send(403, {"error": "This is the view-only Clinic EMR - changes are made on the main PC only"})
        if u.path == "/api/session":  # lets <iframe>/<img> load documents without the header
            # kept for a year in the EMR window's own browser profile: a window Edge restores or reloads (which
            # loses the key from its address) still gets in, and the key is the same after every service restart
            return self.send(200, {"ok": True}, headers={
                "Set-Cookie": f"emr={App.token}; HttpOnly; SameSite=Strict; Path=/; Max-Age=31536000"})
        if u.path == "/api/refresh":  # ⟳ Refresh: drop every calculated result (KPIs, actions, HDF / BP, patient list)
            # and calculate again from the data already read - no rescan of the share. No lock: a calculation that
            # is running now (it can take a minute) must not make the button wait; the next request rebuilds.
            App._sc, App._act, App._sc_ver, App._sc_months = {}, {}, None, None
            App._an, App._an_ver, App._an_months = {}, None, None
            App.plist = (-2, App.plist[1])                     # the census list is rebuilt in the background
            return self.send(200, {"ok": True})
        if u.path == "/api/export":  # any list on screen -> a real Excel file in Documents\Clinic EMR exports, opened
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.utils import get_column_letter
            sheets = [x for x in (body.get("sheets") or []) if isinstance(x, dict)][:40]
            if not sheets:
                return self.send(400, {"error": "Nothing to export on this page."})
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            used = set()
            for sh in sheets:
                nm = re.sub(r"[\\/*?:\[\]]", " ", str(sh.get("name") or "Sheet")).strip()[:28] or "Sheet"
                base, i = nm, 2
                while nm.lower() in used:
                    nm, i = f"{base[:25]} {i}", i + 1
                used.add(nm.lower())
                ws = wb.create_sheet(nm)
                cols = [str(c)[:200] for c in (sh.get("columns") or [])][:60]
                ws.append(cols)
                for c in ws[1]:
                    c.font = Font(bold=True, color="FFFFFF")
                    c.fill = PatternFill("solid", fgColor="123A63")
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                for row in (sh.get("rows") or [])[:20000]:
                    out = []
                    for v in list(row)[:60]:
                        t = str(v if v is not None else "").strip()
                        if re.fullmatch(r"-?\d+(\.\d+)?", t) and not re.fullmatch(r"[12]\d{9}", t) and len(t) < 12:
                            out.append(float(t) if "." in t else int(t))  # numbers stay numbers; IDs stay text
                        else:
                            out.append(t[:32000])
                    ws.append(out)
                wrap = Alignment(wrap_text=True, vertical="top")
                for row in ws.iter_rows(min_row=2):
                    for c in row:
                        if isinstance(c.value, str) and "\n" in c.value:
                            c.alignment = wrap  # one item per line (e.g. each medicine on its own line)
                        elif c.value is not None:
                            c.alignment = Alignment(vertical="top")
                for i, c in enumerate(cols, 1):
                    w = max([len(str(c))] + [max(len(x) for x in str(r[i - 1]).split("\n")) for r in (sh.get("rows") or [])[:500]
                                             if len(r) >= i] or [8])
                    ws.column_dimensions[get_column_letter(i)].width = min(60, max(8, w + 2))
                red, redf = PatternFill("solid", fgColor="FDECEA"), Font(color="C62828", bold=True)
                for m in (sh.get("marks") or [])[:200000]:  # cells shown red in the window (above target)
                    try:
                        c = ws.cell(row=int(m[0]) + 2, column=int(m[1]) + 1)
                    except (TypeError, ValueError, IndexError):
                        continue
                    c.fill, c.font = red, redf
                ws.freeze_panes = "B2" if len(cols) > 8 else "A2"
                if cols:
                    ws.auto_filter.ref = ws.dimensions
            title = re.sub(r"[^\w .()-]", " ", str(body.get("title") or "Clinic EMR")).strip()[:60] or "Clinic EMR"
            folder = os.path.join(os.path.expanduser("~"), "Documents", "Clinic EMR exports")
            os.makedirs(folder, exist_ok=True)
            path = os.path.join(folder, f"{title} {time.strftime('%Y-%m-%d %H%M%S')}.xlsx")
            wb.save(path)
            try:
                os.startfile(path)
            except OSError:
                pass
            return self.send(200, {"path": path})
        if u.path == "/api/scorecard/exclusions":  # KPI tab: upload an N7 exclusion log / add or remove an exclusion
            if not kpi_authorized():
                return self.send(403, {"error": "The KPI tab is not enabled on this PC"})
            import base64
            import scorecard as SC
            act = body.get("action")
            try:
                if act == "upload":
                    res = SC.save_upload(str(body.get("name") or ""), base64.b64decode(body.get("data") or ""),
                                         body.get("month"))
                elif act == "delete_upload":
                    SC.delete_upload(body.get("id"))
                    res = {"ok": True}
                elif act == "upload_modes":  # the patients' HD / HDF mode in the month's lab week
                    res = SC.save_mode_upload(str(body.get("name") or ""), base64.b64decode(body.get("data") or ""),
                                              body.get("month"))
                elif act == "delete_modes":
                    SC.delete_mode_upload(body.get("month"))
                    res = {"ok": True}
                elif act == "add":
                    res = SC.manual_add(body.get("pid"), body.get("code"), body.get("text"), body.get("from"),
                                        body.get("until"), body.get("kind"))
                elif act == "delete_manual":
                    SC.manual_delete(body.get("id"))
                    res = {"ok": True}
                else:
                    return self.send(400, {"error": "unknown action"})
            except ValueError as e:
                return self.send(400, {"error": str(e)})
            except Exception as e:  # never leave the window without an answer
                return self.send(500, {"error": f"Could not save: {e}"})
            with App._sc_lock:  # every month is calculated again with the new exclusions
                App._sc, App._act = {}, {}
            return self.send(200, res)
        if u.path == "/api/rxcheck":  # new medicines on a prescription vs. the patient's current list (names only online)
            pid = str(body.get("pid", ""))
            new = [str(x)[:200] for x in body.get("add", []) if str(x).strip()][:30]
            if not E.ID_RE.fullmatch(pid):
                return self.send(400, {"error": "bad id"})
            con = App.db()
            c, _ = chart_fixed(con, pid)
            current = [m["med"] for m in c["home_meds"]["items"] + c["hd_meds"]["items"]]
            drugs, alerts = meds.interactions(con, current + new, online=True)
            newg = {d["generic"] for d in drugs if d["raw"] in new}
            alerts = [a for a in alerts if a["a"] in newg or a["b"] in newg]
            dup = [d for d in drugs if d["raw"] in new and any(o["generic"] == d["generic"] for o in drugs if o["raw"] in current)]
            return self.send(200, {"alerts": alerts, "online": not meds.STATUS["offline"],
                                   "duplicates": [d["generic"] for d in dup],
                                   "generics": {d["raw"]: d["generic"] for d in drugs if d["raw"] in new}})
        if u.path == "/api/rx":  # a printed prescription is kept in the patient's chart (on this PC only)
            pid = str(body.get("pid", ""))
            if not E.ID_RE.fullmatch(pid) or not isinstance(body.get("data"), dict):
                return self.send(400, {"error": "bad prescription"})
            con = App.db()
            meds._db(con)
            if body.get("reprint"):
                rid = None
            else:
                rid = con.execute("INSERT INTO prescriptions(pid, created, data) VALUES(?,?,?)",
                                  (pid, time.strftime("%Y-%m-%d %H:%M"), json.dumps(body["data"], ensure_ascii=False))).lastrowid
                con.commit()
            # print on the clinic's Excel template (logos); the window falls back to its own page if Excel fails
            try:
                import rx_excel
                path = rx_excel.fill(pid, str(body.get("name") or pid), body["data"], open_it=True)
                return self.send(200, {"id": rid, "excel": path})
            except Exception as e:
                return self.send(200, {"id": rid, "excel": None, "excel_error": f"{type(e).__name__}: {e}"[:300]})
        if u.path == "/api/fix":  # Data review: one or more fixes for one patient, saved with who and when
            pid = str(body.get("pid", ""))
            ops = body.get("ops") or []
            ok_kinds = {"lab", "session", "profile", "med", "doc", "issue"}
            if not E.ID_RE.fullmatch(pid) or not ops or any(o.get("kind") not in ok_kinds or
                                                            o.get("action") not in ("hide", "set", "dismiss") for o in ops):
                return self.send(400, {"error": "bad fix"})
            con = App.db()
            ids = [review.add(con, pid, o["kind"], str(o["key"])[:300], o["action"], o.get("value"),
                              (str(o.get("note") or "")[:300]) or None) for o in ops]
            App.changed()
            return self.send(200, {"ids": ids})
        if u.path == "/api/reviewed":  # tick / untick a patient's month on the KPI flow sheet (who + when kept)
            pid, month = str(body.get("pid", "")), str(body.get("month", ""))
            if not E.ID_RE.fullmatch(pid) or not re.fullmatch(r"\d{4}-\d{2}", month):
                return self.send(400, {"error": "bad review"})
            con = App.db()
            review.set_flow_reviewed(con, pid, month, bool(body.get("done", True)))
            return self.send(200, review.flow_reviewed(con, pid=pid).get(pid, {}))
        if u.path == "/api/undo":
            con = App.db()
            review.undo(con, int(body.get("id", 0)))
            App.changed()
            return self.send(200, {"ok": True})
        if u.path == "/api/scan":
            App.scanner.wake.set()
            return self.send(200, {"ok": True})
        if u.path == "/api/wecare":  # WeCare tab: save the login (encrypted, never echoed), test it, forget it
            act = body.get("action")
            if act == "login":
                user, pw = str(body.get("username") or "").strip(), str(body.get("password") or "")
                if not user or not pw:
                    return self.send(400, {"error": "enter both the username and the password"})
                wecare.save_login(user, pw)
                return self.send(200, {**wecare.test_login(), **wecare.status()})
            if act == "test":
                return self.send(200, {**wecare.test_login(), **wecare.status()})
            if act == "sync":  # read all WeCare requests now (about 15 s)
                try:
                    n = wecare.sync(App.db())
                    App.changed()
                    return self.send(200, {"synced": n, **wecare.status()})
                except Exception as e:
                    return self.send(200, {"error": str(e)[:300], **wecare.status()})
            if act == "docs":  # download every WeCare document now (instead of waiting for the night)
                if wecare.DOCS.get("phase") == "idle":
                    import publish

                    def run():
                        act_p = {p["pid"] for p in App.patients() if p.get("core") and str(p.get("mstatus") or "").lower() == "active"}

                        def batch():
                            try:
                                publish.sync_docs()
                            except Exception:
                                pass
                            App.scanner.version += 1
                        try:
                            wecare.prefetch_docs(App.db(), active=act_p, on_batch=batch)
                        except Exception as e:
                            wecare.DOCS.update(phase="idle", error=str(e)[:200])
                    threading.Thread(target=run, daemon=True).start()
                    time.sleep(0.5)
                return self.send(200, {**wecare.status(), "docs": wecare.DOCS})
            if act == "forget":
                wecare.forget_login()
                return self.send(200, wecare.status())
            return self.send(400, {"error": "bad action"})
        if u.path in ("/api/source", "/api/open_path"):  # Files & folders panel: change one path / show it in Explorer
            import sources
            try:
                if u.path == "/api/open_path":
                    return self.send(200, sources.open_path(body))
                before = E.load_settings()
                res = sources.set_source(body)
                if not res.get("cancelled"):
                    after = E.load_settings()
                    if before.get("master_db") != after.get("master_db"):  # read the new patient list on the next pass
                        App.db().execute("UPDATE files SET mtime=0 WHERE path=?", (after.get("master_db") or "",))
                        App.db().commit()
                    if body.get("key") == "parameter_dictionary":
                        E._dictionary["mtime"] = None  # read the dictionary from the new place
                    print(f"{time.strftime('%Y-%m-%d %H:%M:%S')} source {body.get('key')} set to {res.get('path')}", flush=True)
                    App.scanner.wake.set()
                    App.changed()
                return self.send(200, res)
            except Exception as e:
                return self.send(400, {"error": str(e)[:300] if isinstance(e, ValueError) else f"{type(e).__name__}: {e}"[:300]})
        if u.path == "/api/setup":  # setup wizard: pickers, reading the patient Excel, saving
            import setup_wizard as W
            act = body.get("action")
            try:
                if act == "pick_folder":
                    return self.send(200, {"path": W.pick_folder(str(body.get("title") or "Choose a folder"), body.get("start") or "")})
                if act == "pick_file":
                    return self.send(200, {"path": W.pick_file(str(body.get("title") or "Choose a file"), body.get("start") or "")})
                if act == "inspect":
                    return self.send(200, {"sheets": W.inspect(str(body.get("path") or ""))})
                if act == "values":
                    return self.send(200, {"values": W.values(str(body["path"]), str(body["sheet"]), str(body["column"]))})
                if act == "save":
                    before = E.load_settings()
                    res = W.save(body.get("data") or {})
                    after = E.load_settings()
                    # a new patient list / column choice: read that file again on the next pass
                    if any(before.get(k) != after.get(k) for k in ("master_db", "master_map", "master_sheet", "active_values")):
                        App.db().execute("UPDATE files SET mtime=0 WHERE path=?", (after.get("master_db") or "",))
                        App.db().commit()
                    App.scanner.wake.set()
                    App.changed()
                    return self.send(200, res)
            except Exception as e:
                return self.send(400, {"error": f"{type(e).__name__}: {e}"[:300]})
            return self.send(400, {"error": "bad action"})
        if u.path == "/api/update":  # look for a newer signed release now (it installs and restarts by itself)
            import updater
            threading.Thread(target=updater.check, args=(restart_service,), daemon=True).start()
            return self.send(200, {"started": True})
        if u.path == "/api/alborg/activate":  # the clinic pastes the owner's activation code
            import license
            code = str(body.get("code") or "").strip()
            if not license.verify(code, E.load_settings().get("clinic_name")):
                return self.send(400, {"error": "This code is not valid for this clinic (it is made for one clinic name)"})
            had = alborg is not None
            E.save_settings(alborg_code=code, alborg=True)
            if not load_alborg():
                return self.send(200, {"ok": True, "note": "The code is valid, but it cannot unlock Al Borg in this version. Ask the author for a new code."})
            if not had:
                threading.Thread(target=alborg.auto_loop, daemon=True).start()
            return self.send(200, {"ok": True})
        if u.path == "/api/alborg" and alborg is None:
            return self.send(404, {"error": "Al Borg is not activated for this clinic"})
        if u.path == "/api/alborg" and not alborg_authorized():
            return self.send(403, {"error": "Al Borg is not activated for this clinic"})
        if u.path == "/api/alborg":  # Al Borg labs tab: pick / set the output folder, run a fetch, open files
            act = body.get("action")
            try:
                if act == "pick":
                    return self.send(200, {"dir": alborg.pick_folder(alborg.status()["out_dir"])})
                if act == "set":
                    d = str(body.get("dir") or "").strip()
                    if not d or not os.path.isabs(d):
                        return self.send(400, {"error": "choose a full folder path"})
                    notes = alborg.set_out_dir(d)
                    App.scanner.wake.set()  # the EMR reads the lab file from the new place on the next pass
                    return self.send(200, {"notes": notes, **alborg.status()})
                if act == "run":
                    return self.send(200, {"started": alborg.run_now(), **alborg.status()})
                if act == "schedule":  # automatic fetch daily 6 AM + 6 PM on / off
                    alborg.set_schedule(bool(body.get("on")))
                    return self.send(200, alborg.status())
                if act == "open":
                    alborg.open_path(str(body.get("what")))
                    return self.send(200, {"ok": True})
            except (OSError, KeyError) as e:
                return self.send(500, {"error": str(e)})
            return self.send(400, {"error": "bad action"})
        if u.path == "/api/open":
            row = self.file_row({"id": [str(body.get("id", 0))]})
            if not row:
                return self.send(404, {"error": "not indexed"})
            try:
                if body.get("folder"):
                    subprocess.Popen(["explorer", "/select,", row[0]])
                else:
                    os.startfile(row[0])
            except OSError as e:
                return self.send(500, {"error": str(e)})
            return self.send(200, {"ok": True})
        self.send(404, {"error": "not found"})


# ---------------------------------------------------------------- service / launcher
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


class _Server(ThreadingHTTPServer):
    # Windows lets a second process bind the same port when SO_REUSEADDR is on (the http.server default):
    # take the port exclusively instead, so a second service fails here rather than running alongside
    allow_reuse_address = False

    def server_bind(self):
        if hasattr(__import__("socket"), "SO_EXCLUSIVEADDRUSE"):
            import socket
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def single_instance():
    """One service per PC: a named Windows mutex, held for the life of the process. False if another has it."""
    import ctypes
    k32 = ctypes.windll.kernel32
    service._mutex = k32.CreateMutexW(None, False, "Local\\ClinicEMRViewer" if VIEWER else
                                     "Local\\ClinicEMRService" + (f"-{PORT}" if PORT != 8790 else ""))
    return k32.GetLastError() != 183  # ERROR_ALREADY_EXISTS


def restart_service():
    """After an update: stop serving, free the port and the one-service lock, start the new version, exit."""
    service.restarting = True  # the main thread waits for the new version to be started (see service())

    def go():
        try:
            time.sleep(1)
            srv = service.server
            srv.shutdown()
            srv.server_close()
            import ctypes
            ctypes.windll.kernel32.CloseHandle(service._mutex)
            p = subprocess.Popen([pythonw(), os.path.abspath(__file__), "--service"], cwd=HERE,
                                 creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP, close_fds=True)
            print(time.strftime("%Y-%m-%d %H:%M:%S"), f"restarting as process {p.pid}", flush=True)
        except Exception:
            import traceback
            traceback.print_exc()
        os._exit(0)
    threading.Thread(target=go, daemon=True).start()


def service():
    if running() or not single_instance():
        return  # a service is already running (or starting) on this PC
    server = service.server = _Server(("127.0.0.1", PORT), Handler)
    server.daemon_threads = True
    with open(SERVER_INFO, "w", encoding="utf-8") as f:
        json.dump({"port": PORT, "token": App.token, "pid": os.getpid()}, f)
    global BLOCKED
    import checkin, control, updater
    if not VIEWER:
        try:
            control.check()  # the author's latest on/off notice, before anything starts
        except Exception:
            pass
        BLOCKED = control.blocked()
        threading.Thread(target=control.loop, args=(restart_service,), daemon=True).start()
        threading.Thread(target=checkin.loop, daemon=True).start()  # tell the author's inbox this PC exists (on or off)
        if BLOCKED:  # switched off by the author: no scanning, WeCare or Al Borg - updates still come in
            print(time.strftime("%Y-%m-%d %H:%M:%S"), "switched off by the author", flush=True)
            threading.Thread(target=updater.auto_loop, args=(restart_service,), daemon=True).start()
    if not VIEWER and not BLOCKED:  # the main PC builds everything; the viewer only shows the published copy
        import publish
        threading.Thread(target=App.scanner.run_forever, daemon=True).start()
        if load_alborg():
            threading.Thread(target=alborg.auto_loop, daemon=True).start()  # Al Borg fetch at start, 6 AM and 6 PM
        threading.Thread(target=wecare.auto_loop, args=(App.db,), daemon=True).start()  # WeCare every 30 min
        threading.Thread(target=publish.auto_loop, args=(App.scanner,), daemon=True).start()  # shared copy

        def active_pids():  # WeCare documents of the active census patients are downloaded first
            return {p["pid"] for p in App.patients() if p.get("core") and str(p.get("mstatus") or "").lower() == "active"}

        def docs_batch():  # new documents to the share now; the database copy (which lists them) on the next publish
            try:
                publish.sync_docs()
            except Exception:
                pass
            App.scanner.version += 1
        threading.Thread(target=wecare.docs_loop, args=(App.db, active_pids, docs_batch), daemon=True).start()
        # installed copies: a newer signed release from GitHub is installed by itself (every 6 hours, always on)
        threading.Thread(target=updater.auto_loop, args=(restart_service,), daemon=True).start()
    server.serve_forever()
    while getattr(service, "restarting", False):  # stopped for an update: restart_service() ends the process
        time.sleep(1)


def find_browser():
    for base in (os.environ.get(k, "") for k in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA")):
        for rel in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
            exe = os.path.join(base, rel)
            if base and os.path.exists(exe):
                return exe
    return None


def pythonw():
    exe = sys.executable
    w = os.path.join(os.path.dirname(exe), "pythonw.exe")
    return w if os.path.exists(w) else exe


def open_window():
    info = running()
    if not info:
        subprocess.Popen([pythonw(), os.path.abspath(__file__), "--service"], cwd=HERE,
                         creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP,
                         close_fds=True)
        for _ in range(40):
            time.sleep(0.5)
            info = running()
            if info:
                break
    if not info:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, f"Clinic EMR could not start.\nSee {LOG}", "Clinic EMR", 0x10)
        return
    url = f"http://127.0.0.1:{info['port']}/#t={info['token']}"
    exe = find_browser()
    if exe:
        subprocess.Popen([exe, "--app=" + url, "--window-size=1500,950",
                          "--user-data-dir=" + os.path.join(E.DATA_DIR, "browser-profile")])
    else:
        webbrowser.open(url)


if __name__ == "__main__":
    if "--service" in sys.argv:
        sys.stdout = sys.stderr = open(LOG, "a", encoding="utf-8", buffering=1)
        print(time.strftime("%Y-%m-%d %H:%M:%S"), "service starting")
        try:
            service()
        except Exception:
            import traceback
            traceback.print_exc()
    else:
        open_window()
