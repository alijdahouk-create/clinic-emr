"""KPI tab, Action view (owner, 2026-12-02): what to DO this month to move the KPIs.

Built ON TOP of scorecard.compute(): it reuses that month's population, lab week, post-repeat values, exclusions
and KPI results exactly as calculated there, and never recalculates a KPI differently. Sections:
  needle     - per KPI below target: the out-of-range patients who still count, nearest to the range first
  tracker    - lab-week tracker (drawn / not yet / missed session / next session before Sunday)
  suggest    - exclusion finder (anemia DVEXCLUSION_010, BMD non-compliance / parathyroidectomy) - suggestions only
  forecast   - month-end best case per KPI if every still-possible repeat comes back in range
  joiners    - patients entering the > 90 / > 180-day denominators on the 1st of next month
  prompts    - treatment REVIEW prompts (decision support, never a prescription); thresholds in REVIEW below
"""
import datetime as dt
import json
import os
import re

import emr_core as E
import scorecard as SC

# ---- treatment review thresholds: ONE place, the owner aligns them with the clinic protocol -------------------
REVIEW = {
    "tsat_low": 20,          # TSAT < 20 %            -> iron review
    "ferritin_low": 200,     # ferritin < 200 ng/ml   -> iron review
    "hb_low": 10,            # Hb < 10 g/dl and falling (on ESA) -> ESA dose review; not on ESA -> anemia / ESA start review
    "hb_high": 12,           # Hb > 12 g/dl and rising (on ESA) -> ESA dose review
    "po4_high": 5.5,         # PO4 > 5.5 mg/dl        -> binder / diet review
    "pth_low": 150,          # iPTH < 150 pg/ml       -> vitamin D / cinacalcet review
    "pth_high": 600,         # iPTH > 600 pg/ml       -> vitamin D / cinacalcet review
    "alb_low": 3.5,          # albumin <= 3.5 g/dl    -> nutrition review
    "ktv_low": 1.4,          # Kt/V < 1.4 (MOH)       -> dialysis prescription review
}
# ESA names as they appear in the N7 HD / home medication extracts (Recormon, Binocrit, Eprex...)
ESA_RE = re.compile(r"epoetin|darbepoetin|recormon|eprex|aranesp|mircera|binocrit|retacrit|methoxy ?polyethylene", re.I)
# dialysis groups from the Swidi DB shift ('Sat - 1st', 'Sun - 2nd'): Python weekday numbers (Mon = 0)
GROUP_DAYS = {"sat": (5, 0, 2), "sun": (6, 1, 3)}
DAY = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
LAB_KINDS = ("lab", "map_avg", "idwg")  # patient-level KPIs a doctor can still act on this month


def _iso(d):
    return d.isoformat() if d else None


def _prev_month(month, back=1):
    y, m = map(int, month.split("-"))
    m -= back
    while m < 1:
        y, m = y - 1, m + 12
    return f"{y}-{m:02d}"


def _group(shift):
    s = str(shift or "").strip().lower()
    return "sat" if s.startswith("sat") else "sun" if s.startswith("sun") else None


def _sched_days(shift, lo, hi):
    """Scheduled dialysis dates between lo and hi (inclusive) for a Swidi DB shift."""
    g = _group(shift)
    if not g or not lo or not hi:
        return []
    out, d = [], lo
    while d <= hi:
        if d.weekday() in GROUP_DAYS[g]:
            out.append(d)
        d += dt.timedelta(days=1)
    return out


def _next_day(shift, today):
    days = _sched_days(shift, today, today + dt.timedelta(days=7))
    return days[0] if days else None


def _expected_lab_week(con, month):
    """Before the lab week: the same 'n-th Monday' the last 3 months used (the clinic draws in the first full week)."""
    nths = []
    for b in (1, 2, 3):
        w = SC.lab_week(con, _prev_month(month, b))
        if w:
            nths.append((w[0].day - 1) // 7)
    n = max(set(nths), key=nths.count) if nths else 0
    y, m = map(int, month.split("-"))
    first = dt.date(y, m, 1)
    mon = first + dt.timedelta(days=(7 - first.weekday()) % 7) + dt.timedelta(days=7 * n)
    return mon, mon + dt.timedelta(days=6)


# Test names as written in the urgent-lab trackers ('Test to do') -> the KPI's test (first word, lower case)
REQ_TEST = {"bun": "Kt/V", "ktv": "Kt/V", "kt": "Kt/V",  # a Kt/V repeat is ordered as 'BUN (Pre and Post HD)'
            "hb": "Hemoglobin", "cbc": "Hemoglobin", "hemoglobin": "Hemoglobin", "haemoglobin": "Hemoglobin",
            "phosphorus": "Phosphorus", "phosphorous": "Phosphorus", "po4": "Phosphorus", "phos": "Phosphorus",
            "potasium": "Potassium", "potassium": "Potassium", "k": "Potassium", "ferritin": "Ferritin",
            "albumin": "Albumin", "alb": "Albumin", "pth": "PTH", "ipth": "PTH", "parathyroid": "PTH",
            "ca": "Calcium", "calcium": "Calcium", "tsat": "Transferrin Saturation", "transferrin": "Transferrin Saturation"}


def requested_repeats(con, start, end):
    """Repeats asked for in the urgent-lab trackers (owner, 2026-12-09): {(pid, test): sorted due dates} for tests due
    in [start, end]. Read from what the scanner already stored (kind 'lab_request': 'Test to do' + 'Date To do the
    Test'), only from files under the 'urgent_labs_dir' folder (Files & folders panel) - every tracker when not set.
    Nothing here is a lab result; trackers are never a lab source."""
    import re
    folder = os.path.normcase(os.path.normpath(E.load_settings().get("urgent_labs_dir") or ""))
    out = {}
    for pid, d, data, path in con.execute(
            "SELECT r.pid, r.date, r.data, f.path FROM records r INDEXED BY ix_rec_kind JOIN files f ON f.id = r.file_id "
            "WHERE r.kind='lab_request' AND r.date >= ? AND r.date <= ?", (_iso(start), _iso(end))):
        if folder and not os.path.normcase(path or "").startswith(folder + os.sep):
            continue
        try:
            x = json.loads(data)
        except (TypeError, ValueError):
            continue
        key = (re.split(r"[^a-z0-9]", str(x.get("test") or "").strip().lower()) or [""])[0]
        test = REQ_TEST.get(key)
        if test:
            out.setdefault((pid, test), set()).add(str(d)[:10])
    return {k: sorted(v) for k, v in out.items()}


def _master(con):
    mfid, _ = E.master_file(con)
    out = {}
    if mfid:
        for p, d in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            r = json.loads(d)
            out[p] = {"shift": r.get("Shift"), "doc": r.get("1ry_physician"), "join": E.to_date(r.get("Join")),
                      "status": str(r.get("Status") or "").strip()}
    return out


def _esa_history(con, since):
    """pid -> sorted [(date, on_esa)] from every N7 HD-med (weekly) and home-med snapshot since 'since'."""
    snaps = {}
    for p, d, data in con.execute(
            """SELECT r.pid, f.extract_date, r.data FROM records r INDEXED BY ix_rec_kind JOIN files f ON f.id=r.file_id
               WHERE r.kind='hd_med' AND f.extract_date >= ?""", (since,)):
        k = snaps.setdefault(p, {}).setdefault(d[:10], False)
        if not k and ESA_RE.search(str(json.loads(data).get("med") or "")):
            snaps[p][d[:10]] = True
    for p, d, data in con.execute(
            "SELECT pid, date, data FROM records INDEXED BY ix_rec_kind WHERE kind='home_med' AND date >= ?", (since,)):
        if d and ESA_RE.search(str(json.loads(data).get("med") or "")):
            snaps.setdefault(p, {})[d[:10]] = True
    return {p: sorted(v.items()) for p, v in snaps.items()}


def _ptx_evidence(con, pids):
    """Parathyroidectomy mentions in the chart (history / notes / hospital records): pid -> [(date, kind, text)]."""
    out = {}
    if not pids:
        return out
    for p, kind, d, data in con.execute(
            """SELECT pid, kind, date, data FROM records INDEXED BY ix_rec_kind
               WHERE kind IN ('comorb','notes','hosp') AND lower(data) LIKE '%parathyroidectom%'"""):
        if p not in pids:
            continue
        txt = " ".join(str(v) for v in json.loads(data).values() if isinstance(v, (str, int, float)))
        m = re.search(r"[^.;\n]{0,80}parathyroidectom[^.;\n]{0,80}", txt, re.I)
        out.setdefault(p, []).append((str(d or "")[:10], kind, (m.group(0) if m else txt[:160]).strip()))
    for v in out.values():
        v.sort(reverse=True)
    return out


def _codes(con):
    """The exact N7 codes + texts from the exclusion logs (uploaded + share): dv010, ptx performed / planned, non-compliance."""
    try:
        opts = SC.exclusion_options(SC.uploaded_logs() + SC.share_logs(con))
    except Exception:
        opts = []
    pick = lambda f, code, text: next(({"code": o["code"], "text": o["text"], "from_logs": True} for o in opts if f(o)),
                                      {"code": code, "text": text, "from_logs": False})
    num = lambda o: int((re.search(r"exclusion_?0*(\d+)", o["code"], re.I) or [0, 0])[1])
    return {
        "dv010": pick(lambda o: "dv010" in SC.row_groups(o), "DVEXCLUSION_010",
                      "Haemoglobin above 12 continuously without erythropoietin therapy"),
        "ptx_done": pick(lambda o: "ptx" in SC.row_groups(o), "DVEXCLUSION_001", "Parathyroidectomy performed"),
        "ptx_planned": pick(lambda o: o["type"] == "BMD" and num(o) == 3, "DVEXCLUSION_003",
                            "Parathyroidectomy planned / referred"),
        "noncompliance": pick(lambda o: o["type"] == "BMD" and re.search(r"compli", o["text"], re.I), "DVEXCLUSION_004",
                              "Non-compliance to medications or diet"),
    }


def _row_of(k, pid):
    return next((r for r in k["emr"]["rows"] if r["pid"] == pid), None)


def _points(k, pid):
    """% points the KPI gains if this patient is excluded (only when OUT of range: they leave the denominator)."""
    r = _row_of(k, pid)
    e = k["emr"]
    if not r or r["state"] != "out" or not e["n"] or e["n"] < 2:
        return None
    return round(100 * (e["in"] / (e["n"] - 1) - e["in"] / e["n"]), 1)


def _affects(groups, k):
    x = k.get("exc")
    if not x or k.get("hidden") or k.get("off_month"):
        return False
    return ("ptx" in groups) if x == "ptx" else (x in groups)


def build(con, month, get, today=None):
    """get(month) -> scorecard.compute() result for that month (the server's cache); SC.LAST[month] its internals."""
    today = today or dt.date.today()
    res = get(month)
    inn = SC.LAST.get(month) or {}
    pop, lw_pids = inn.get("pop") or {}, inn.get("lw_pids") or set()
    start, end, _ = SC._month_bounds(month)
    master = _master(con)
    lw = tuple(dt.date.fromisoformat(x) for x in res["lab_week"]) if res.get("lab_week") else None
    kpis = res.get("kpis") or []
    K = {k["id"]: k for k in kpis}
    info = lambda p: {"pid": p, "name": (pop.get(p) or {}).get("name") or p, "doc": (master.get(p) or {}).get("doc") or "",
                      "shift": (master.get(p) or {}).get("shift") or ""}
    wait = lambda k: bool(res.get("need_bmd_log")) if k.get("exc") == "mbd" else \
        bool(res.get("need_exclusion_log")) and bool(k.get("exc") or k["id"] == "d_cvcp")

    # earlier months (post-repeat values, lab-week attendance) - the same compute() results the KPI tab shows
    prev = {}
    for b in (1, 2, 3):
        m = _prev_month(month, b)
        try:
            get(m)
            prev[m] = SC.LAST.get(m) or {}
        except Exception:
            prev[m] = {}
    months3 = [month] + [_prev_month(month, b) for b in (1, 2, 3)]
    pops = {month: pop, **{m: (prev[m].get("pop") or {}) for m in prev}}

    def latest(pid, test):
        """Newest post-repeat value of a test over this month and the 3 before: (v, date, month)."""
        for m in months3:
            x = ((pops.get(m) or {}).get(pid) or {}).get("vals", {}).get(test)
            if x and x[0] is not None:
                return x[0], x[1], m
        return None

    # ---- 1 + 4: who moves the needle, month-end forecast ------------------------------------------------------
    try:
        reqs = requested_repeats(con, start, end)
    except Exception:
        reqs = {}

    def asked(p, k, deadline):
        """Due dates of repeats requested for this KPI's test (corrected Ca: a Ca or an albumin repeat) up to the deadline."""
        tests = ("Calcium", "Albumin") if str(k.get("test") or "").startswith("Calcium") else (k.get("test"),)
        return sorted({d for t in tests for d in reqs.get((p, t), ()) if d <= _iso(deadline)})
    needle, forecast = [], []
    for k in kpis:
        if k.get("hidden") or k.get("off_month") or k["kind"] not in LAB_KINDS or k.get("target") is None:
            continue
        e = k["emr"]
        davita = k["std"] != "MOH"
        if k["kind"] == "idwg" or (k["kind"] == "lab" and davita):
            deadline = lw[1] if lw else end  # DaVita repeats / IDWG: only up to the lab-week Sunday
        else:
            deadline = end  # MOH: repeats (and every MAP session) count to month end
        rows = []
        for r in e["rows"]:
            if r["state"] == "out" or (r["state"] == "missing" and k.get("den") == "all"):
                p = r["pid"]
                nxt = _next_day(info(p)["shift"], today)
                possible = bool(today <= deadline and nxt and nxt <= deadline)
                gap = SC._gap(k, r["v"]) if isinstance(r["v"], (int, float)) else None
                lo, hi = k.get("lo"), k.get("hi")
                v = r["v"]
                dist = None
                if isinstance(v, (int, float)):
                    dist = round((lo - v) if lo is not None and v < lo else (v - hi) if hi is not None and v > hi else 0, 2)
                rows.append({**info(p), "v": v, "state": r["state"], "gap": gap, "dist": dist, "possible": possible,
                             "next": _iso(nxt) if possible or nxt else None, "deadline": _iso(deadline),
                             "requested": asked(p, k, deadline)})
        rows.sort(key=lambda x: (x["gap"] is None, x["gap"] if x["gap"] is not None else 9, not x["possible"],
                                 str(x["name"]).lower()))
        pending = sum(1 for x in rows if x["possible"])
        best = (e["in"] + pending) / e["n"] if e["n"] else None
        fc = {"id": k["id"], "std": k["std"], "name": k["name"], "kind": k["kind"], "target": k["target"],
              "n": e["n"], "in": e["in"], "pct": e["pct"], "met": e["met"], "needed": e["needed"],
              "pending": pending, "requested": sum(1 for x in rows if x["requested"]), "best": best, "reach": None if best is None else best >= k["target"],
              "deadline": _iso(deadline), "closed": today > deadline, "wait": wait(k),
              "official": bool(k.get("official"))}
        forecast.append(fc)
        if e["met"] is False and e["needed"]:
            needle.append({**fc, "range": _range_txt(k), "rows": rows})

    # ---- 2: lab-week tracker ------------------------------------------------------------------------------------
    expected = lw or _expected_lab_week(con, month)
    phase = "before" if (not lw and today <= expected[1]) or today < expected[0] else \
        "after" if today > expected[1] else "during"
    if not lw and today > expected[1]:
        phase = "nolabs"
    late = phase == "during" and today.weekday() >= 3  # from Thursday of the lab week
    fail_if_missing = [k["name"] for k in kpis if k.get("den") == "all" and not k.get("hidden")]
    track = []
    for p, P in pop.items():
        if P["days"] <= 90:
            continue
        sh = info(p)["shift"]
        sched = _sched_days(sh, expected[0], expected[1])
        attended = sorted({s["date"][:10] for s in P.get("lw_sess") or []})
        drawn = p in lw_pids
        row = {**info(p), "days": P["days"], "group": {"sat": "Sat / Mon / Wed", "sun": "Sun / Tue / Thu"}.get(_group(sh), "?"),
               "sched": [_iso(d) for d in sched], "attended": attended, "drawn": P.get("draw") if drawn else None}
        if drawn:
            row["status"] = "drawn"
        elif phase == "before":
            row["status"] = "scheduled"
        else:
            missed = [_iso(d) for d in sched if d < today and _iso(d) not in attended]
            left = [_iso(d) for d in sched if d >= today]
            row.update(missed=missed, left=left)
            if phase in ("after", "nolabs"):
                row["status"] = "not drawn"
            elif left:
                row["status"] = "not drawn yet"
            else:
                row["status"] = "no session left"
            row["risk"] = phase == "during" and not left and late
            if attended and not drawn:
                row["note"] = "attended, no result in the EMR yet"
        track.append(row)
    order = {"no session left": 0, "not drawn yet": 1, "not drawn": 1, "scheduled": 2, "drawn": 3}
    track.sort(key=lambda x: (order.get(x["status"], 5), not x.get("risk"), str(x["name"]).lower()))
    tracker = {"phase": phase, "week": [_iso(expected[0]), _iso(expected[1])], "expected": not lw, "late": late,
               "drawn": sum(1 for x in track if x["status"] == "drawn"), "total": len(track),
               "risk": sum(1 for x in track if x.get("risk")), "rows": track,
               "fail_if_missing": fail_if_missing}

    # ---- 3: exclusion finder (suggestions only) ------------------------------------------------------------------
    codes = _codes(con)
    manual = SC.manual_list()
    man_groups = {}
    for x in manual:
        if not x.get("until") or x["until"] >= _iso(start):
            man_groups.setdefault(x.get("pid"), set()).update(SC.row_groups(x))
    # a month whose own log is not in yet: exclusions still open in the newest N7 log count as already in place
    try:
        logs = sorted(SC.uploaded_logs() + SC.share_logs(con), key=lambda l: (l["date"], l["uploaded"]))
    except Exception:
        logs = []
    if logs:
        for e in logs[-1]["rows"]:
            u = str(e.get("until") or "")
            if not u or u in ("None",) or u >= _iso(start):
                man_groups.setdefault(e.get("pid"), set()).update(SC.row_groups(e))
    since = _iso(dt.date(start.year - 1, start.month, 1))
    esa = _esa_history(con, since)
    suggest = []
    anemia_k = [k for k in kpis if _affects({"anemia", "dv010"}, k)]
    for p, P in pop.items():
        if "dv010" in P["excl"] or "dv010" in man_groups.get(p, set()):
            continue
        hb = []  # consecutive monthly post-repeat Hb, newest month with a value first
        for m in months3:
            x = ((pops.get(m) or {}).get(p) or {}).get("vals", {}).get("Hemoglobin")
            if x and x[0] is not None:
                hb.append((m, x[0], x[1]))
            elif hb:
                break
            if len(hb) == 3:
                break
        if len(hb) < 3 or not all(v > 12 for _, v, _ in hb):
            continue
        if [m for m, _, _ in hb] != sorted([m for m, _, _ in hb], reverse=True) or \
                hb[2][0] != _prev_month(hb[0][0], 2):
            continue  # not 3 consecutive months
        lo = hb[-1][0] + "-01"
        snaps = esa.get(p) or []
        inwin = [(d, on) for d, on in snaps if d >= lo]
        if any(on for _, on in inwin):
            continue
        last_esa = max((d for d, on in snaps if on), default=None)
        pts = {k["id"]: _points(k, p) for k in anemia_k}
        suggest.append({**info(p), "type": "Anemia", **codes["dv010"],
                        "evidence": [f"Hb {v} on {d}" for _, v, d in hb] + [
                            f"no ESA on the medication lists since {last_esa}" if last_esa else
                            ("no ESA on any medication list in the last 12 months" if snaps else
                             "no medication list found for these months - check ESA by hand")],
                        "points": {kid: v for kid, v in pts.items() if v}, "esa_checked": bool(inwin)})
    # BMD: the existing MOH bone plan + evidence (missed sessions, months without lab-week labs, parathyroidectomy)
    bmd = res.get("bmd_plan") or {}
    plan = set(bmd.get("plan") or [])
    bone = [k for k in kpis if k.get("exc") in ("mbd", "ptx")]
    ptx = _ptx_evidence(con, set(pop))
    seen = set()
    for c in bmd.get("candidates") or []:
        p = c["pid"]
        P = pop.get(p) or {}
        if "mbd" in man_groups.get(p, set()):
            continue
        seen.add(p)
        sched = _sched_days(info(p)["shift"], start, min(end, today - dt.timedelta(days=1)))
        att = {s["date"][:10] for s in P.get("sessions") or []}
        missed = [d for d in sched if _iso(d) not in att]
        nolab = [m for m in months3[1:] if prev.get(m) and p in ((prev[m].get("pop") or {})) and
                 p not in (prev[m].get("lw_pids") or set())]
        ev = [f"out of range: " + ", ".join(f"{_short(K[x])} {c['values'].get(x)}" for x in c["out"])]
        if missed:
            ev.append(f"{len(missed)} missed session(s) this month ({', '.join(d.strftime('%d/%m') for d in missed[:6])})")
        if nolab:
            ev.append("no lab-week labs in " + ", ".join(nolab))
        code = codes["noncompliance"]
        if ptx.get(p):
            d, kind, txt = ptx[p][0]
            done = re.search(r"perform|done|post|s/p|status post|underwent", txt, re.I)
            code = codes["ptx_done"] if done else codes["ptx_planned"]
            ev.append(f"{kind} {d}: “{txt[:140]}”")
        groups = SC.row_groups({"code": code["code"], "text": code["text"]})
        pts = {k["id"]: _points(k, p) for k in bone if _affects(groups, k)}
        suggest.append({**info(p), "type": "BMD", **code, "evidence": ev, "plan": p in plan,
                        "compliance_evidence": bool(missed or nolab), "points": {kid: v for kid, v in pts.items() if v}})
    for p, ev in ptx.items():  # a parathyroidectomy in the chart, but not (yet) a bone-KPI candidate
        P = pop.get(p)
        if not P or p in seen or "ptx" in P["excl"] or "ptx" in man_groups.get(p, set()):
            continue
        d, kind, txt = ev[0]
        done = re.search(r"perform|done|post|s/p|status post|underwent", txt, re.I)
        code = codes["ptx_done"] if done else codes["ptx_planned"]
        if not done and "mbd" in P["excl"]:
            continue
        groups = SC.row_groups({"code": code["code"], "text": code["text"]})
        pts = {k["id"]: _points(k, p) for k in bone if _affects(groups, k)}
        suggest.append({**info(p), "type": "BMD", **code, "evidence": [f"{kind} {d}: “{txt[:140]}”"],
                        "plan": False, "points": {kid: v for kid, v in pts.items() if v}})
    # anemia first; BMD: the plan rows (reach target), then those with compliance / parathyroidectomy evidence
    suggest.sort(key=lambda s: (s["type"] != "Anemia", not s.get("plan"), not s.get("compliance_evidence", True),
                                -sum(s["points"].values()), str(s["name"]).lower()))

    # ---- 5: patients joining next month ---------------------------------------------------------------------------
    nxt_start = end + dt.timedelta(days=1)
    span = (nxt_start - start).days
    RANGES = [("Hemoglobin", "Hb", 10, 12, False), ("Kt/V", "Kt/V", 1.4, None, False),
              ("Albumin", "Albumin", 3.5, None, True), ("Phosphorus", "PO4", 2.5, 5.5, False),
              ("Calcium (Corrected)", "cCa", 8.42, 10, False), ("Potassium", "K", 3.5, 5.5, False),
              ("Ferritin", "Ferritin", 200, 600, False), ("Transferrin Saturation", "TSAT", 20, 50, False),
              ("PTH", "iPTH", 150, 600, False)]
    joiners = []
    for p, P in pop.items():
        st = ((master.get(p) or {}).get("status") or "").lower()
        if not st.startswith("active"):
            continue
        dn = P["days"] + span
        enters = [x for x, lim in (("> 90 days", 90), ("> 180 days", 180)) if P["days"] <= lim < dn]
        if not enters:
            continue
        vals, flags = [], []
        for test, short, lo, hi, gt in RANGES:
            x = latest(p, test)
            if test == "PTH" and not x:
                continue  # quarterly - only flagged when there is one
            if not x:
                flags.append(f"{short} missing")
                vals.append({"t": short, "v": None})
                continue
            v = x[0]
            bad = (lo is not None and (v <= lo if gt else v < lo)) or (hi is not None and v > hi)
            vals.append({"t": short, "v": v, "d": x[1], "bad": bad})
            if bad:
                flags.append(f"{short} {v}")
        joiners.append({**info(p), "days_now": P["days"], "days_next": dn, "enters": enters, "values": vals,
                        "flags": flags})
    joiners.sort(key=lambda j: (-len(j["flags"]), str(j["name"]).lower()))

    # ---- 6: treatment review prompts ------------------------------------------------------------------------------
    prompts = {}
    for p, P in pop.items():
        st = ((master.get(p) or {}).get("status") or "").lower()
        if not st.startswith("active"):
            continue
        out = review_prompts(p, latest, esa.get(p) or [], months3, pops, today)
        if out:
            prompts[p] = {**info(p), "items": out}
    plist = sorted(prompts.values(), key=lambda x: (-len(x["items"]), str(x["name"]).lower()))

    at_risk = [f for f in forecast if f["met"] is False and not f["wait"] and not f["official"]]
    return {"month": month, "today": _iso(today), "lab_week": res.get("lab_week"), "needle": needle, "forecast": forecast,
            "tracker": tracker, "suggest": suggest, "codes": codes, "joiners": joiners, "next_month": _iso(nxt_start)[:7],
            "prompts": plist, "thresholds": REVIEW,
            "at_risk": {"kpis": len(at_risk), "patients": sum(f["needed"] or 0 for f in at_risk)},
            "check": {"over90_lw": res.get("over90_lw"), "hd": sum(1 for r in (K.get("HD_hb") or {"emr": {"rows": []}})["emr"]["rows"])}}


def _short(k):
    return {"m_cca": "cCa", "m_po4": "PO4", "m_pth": "iPTH"}.get(k["id"], k.get("test") or k["name"])


def _range_txt(k):
    lo, hi = k.get("lo"), k.get("hi")
    if lo is not None and hi is not None:
        return f"{lo}–{hi}"
    if lo is not None:
        return f"{'>' if k.get('gt') else '≥'} {lo}"
    if hi is not None:
        return f"{'<' if k['kind'] == 'idwg' else '≤'} {hi}"
    return ""


def review_prompts(pid, latest, esa_snaps, months3, pops, today):
    """Review prompts for one patient - wording 'review', never a prescription. Thresholds: REVIEW."""
    R = REVIEW
    out = []

    def val(test):
        # owner (2026-12-07): only the selected month's own results - December view = December labs, November = November
        x = latest(pid, test)
        return x if x and x[2] == months3[0] else None
    ts, fe = val("Transferrin Saturation"), val("Ferritin")
    if (ts and ts[0] < R["tsat_low"]) or (fe and fe[0] < R["ferritin_low"]):
        out.append({"area": "Iron", "title": "Iron review",
                    "why": ", ".join(x for x in (ts and f"TSAT {ts[0]} %", fe and f"ferritin {fe[0]}") if x)})
    hbs = []
    for m in months3[:3]:
        x = ((pops.get(m) or {}).get(pid) or {}).get("vals", {}).get("Hemoglobin")
        if x and x[0] is not None:
            hbs.append(x[0])
    hbs.reverse()  # oldest -> newest
    on_esa = bool(esa_snaps) and esa_snaps[-1][1]
    hb = val("Hemoglobin")
    if hb:
        trend = " → ".join(str(v) for v in hbs) if len(hbs) > 1 else str(hb[0])
        falling = len(hbs) > 1 and hbs[-1] < hbs[0]
        rising = len(hbs) > 1 and hbs[-1] > hbs[0]
        if on_esa and hb[0] < R["hb_low"] and (falling or len(hbs) < 2):
            out.append({"area": "Anemia", "title": "ESA dose review (Hb falling below %s)" % R["hb_low"], "why": f"Hb {trend}, on ESA"})
        elif on_esa and hb[0] > R["hb_high"] and (rising or len(hbs) < 2):
            out.append({"area": "Anemia", "title": "ESA dose review (Hb above %s)" % R["hb_high"], "why": f"Hb {trend}, on ESA"})
        elif not on_esa and hb[0] < R["hb_low"]:
            out.append({"area": "Anemia", "title": "Anemia review (no ESA on the medication list)", "why": f"Hb {trend}"})
    po = val("Phosphorus")
    if po and po[0] > R["po4_high"]:
        out.append({"area": "Bone", "title": "Binder / diet review", "why": f"PO4 {po[0]}"})
    pth = val("PTH")
    if pth and not (R["pth_low"] <= pth[0] <= R["pth_high"]):
        out.append({"area": "Bone", "title": "Vitamin D / cinacalcet review", "why": f"iPTH {pth[0]}"})
    al = val("Albumin")
    if al and al[0] <= R["alb_low"]:
        out.append({"area": "Nutrition", "title": "Nutrition review", "why": f"albumin {al[0]}"})
    kt = val("Kt/V")
    if kt and kt[0] < R["ktv_low"]:
        out.append({"area": "Adequacy", "title": "Dialysis prescription review", "why": f"Kt/V {kt[0]}"})
    return out
