"""Monthly KPI score card (MOH + DaVita BALANCED DSQI + DaVita Interstellar HD / HDF), computed from the
EMR's own N7 data and cross-checked against the clinic's monthly score card workbooks.

Rules (owner, 2026-12-01), modelled on 'Score card 2026 - mode_current.xlsx' sheet '>90 (MAIN) post_rep':
  * Patients: the Swidi DB master list only (no guests / visitors), in the clinic that month.
  * Days in clinic are counted from the 1st of the month: > 90 days for every KPI, except the MOH KPIs whose
    definition says 180 days (corrected Ca, phosphorus, iPTH, albumin): > 180 days.
  * Lab week = the Monday-Sunday week of the month with the most haemoglobin draws (the clinic draws monthly
    labs in one week). A patient counts only if their labs were drawn in that week.
  * The value is 'post repeat', as in the score card: results count from the start of the lab week to the end
    of the month, and a later repeat replaces the lab-week result. iPTH is quarterly: the same window in each
    of the last 3 months, latest result wins.
  * An exclusion only removes a patient who is OUT of target (in-target excluded patients still count),
    except vascular-access KPIs, where VAC-excluded patients leave the denominator (MOH wording).
  * The score card column for a past month applies the same rules to the values in that month's score card
    workbook (src 'scorecard'), so the two can be compared side by side.
"""
import datetime as dt
import json
import math
import re

import analytics
import emr_core as E

# kind: lab (one value per patient) | map_sessions (per session) | map_avg / idwg (per-patient average of the
# month's sessions) | access (AVF/AVG share) | cvc / cvc_pending (CVC share, lower is better) |
# conv (HDF sessions >= 23 L) | missing (share of lab-week patients with a missing core lab, lower is better)
R = lambda **k: {"lo": None, "hi": None, "gt": False, "days": 90, "exc": None, "target": None, "better": "up",
                 "mode": None, "kind": "lab", "quarterly": False, **k}
RULES = [
    # ---- MOH (MOH EXTERNAL sheet) ----
    R(id="m_hb", std="MOH", name="Hemoglobin 10–12 g/dl", test="Hemoglobin", lo=10, hi=12, exc="anemia", target=.85),
    R(id="m_tsat", std="MOH", name="TSAT 20–40 %", test="Transferrin Saturation", lo=20, hi=40, exc="anemia"),
    R(id="m_ferr", std="MOH", name="Ferritin 200–600 ng/ml", test="Ferritin", lo=200, hi=600, exc="anemia"),
    R(id="m_ktv", std="MOH", name="Kt/V ≥ 1.4", test="Kt/V", lo=1.4, target=.85),
    R(id="m_idwg", std="MOH", name="Average IDWG < 4 %", test=None, kind="idwg", hi=4, target=.85),
    R(id="m_map", std="MOH", name="Average post-MAP ≤ 105 mmHg", test=None, kind="map_avg", hi=105, target=.85),
    R(id="m_avf", std="MOH", name="AVF / AVG as primary access", test=None, kind="access", exc="vac", target=.90),
    R(id="m_cca", std="MOH", name="Corrected Ca 8.42–10 mg/dl (>180 d)", test="Calcium (Corrected)", lo=8.42, hi=10,
      days=180, exc="mbd", target=.85),
    R(id="m_po4", std="MOH", name="Phosphorus 2.5–5.5 mg/dl (>180 d)", test="Phosphorus", lo=2.5, hi=5.5, days=180,
      exc="mbd", target=.85),
    R(id="m_pth", std="MOH", name="iPTH 150–600 pg/ml (>180 d, quarterly)", test="PTH", lo=150, hi=600, days=180,
      exc="mbd", target=.85, quarterly=True),
    R(id="m_alb", std="MOH", name="Albumin > 3.5 g/dl (>180 d)", test="Albumin", lo=3.5, gt=True, days=180, target=.85),
    # ---- DaVita BALANCED DSQI ----
    R(id="d_map", std="DSQI", name="Post-MAP ≤ 105 (all sessions of the month)", test=None, kind="map_sessions", hi=105,
      target=.80),
    # score card '>90 (MAIN) post_rep' X5: "ferritin davita (200-600) 60%", Hb exclusion applied
    R(id="d_ferr", std="DSQI", name="Ferritin 200–600 ng/ml", test="Ferritin", lo=200, hi=600, exc="anemia", target=.60),
    R(id="d_pth", std="DSQI", name="iPTH 150–600 pg/ml (quarterly)", test="PTH", lo=150, hi=600, exc="ptx", target=.75,
      quarterly=True),
    R(id="d_alb", std="DSQI", name="Albumin ≥ 3.5 g/dl", test="Albumin", lo=3.5, target=.95),
    R(id="d_k", std="DSQI", name="Potassium 3.5–5.5 mmol/l", test="Potassium", lo=3.5, hi=5.5, target=.85),
    R(id="d_cvcp", std="DSQI", name="Pending CVC (CVC, no VAC exclusion)", test=None, kind="cvc_pending", target=.05,
      better="down"),
]
for _m, _ktv, _po4, _cvc in (("HD", .92, .82, .28), ("HDF", .95, .80, .10)):
    _s = f"Interstellar {_m}"
    RULES += [
        R(id=f"{_m}_hb", std=_s, mode=_m, name="Hemoglobin 10–12 g/dl", test="Hemoglobin", lo=10, hi=12, exc="anemia",
          target=.80),
        R(id=f"{_m}_ktv", std=_s, mode=_m, name="Kt/V ≥ 1.3", test="Kt/V", lo=1.3, target=_ktv),
        R(id=f"{_m}_po4", std=_s, mode=_m, name="Phosphorus ≤ 5.5 mg/dl", test="Phosphorus", hi=5.5, target=_po4),
        R(id=f"{_m}_tsat", std=_s, mode=_m, name="TSAT 20–50 %", test="Transferrin Saturation", lo=20, hi=50,
          exc="anemia"),
        R(id=f"{_m}_ferr", std=_s, mode=_m, name="Ferritin 200–600 ng/ml", test="Ferritin", lo=200, hi=600, exc="anemia"),
        R(id=f"{_m}_cca", std=_s, mode=_m, name="Corrected Ca ≤ 10.2 mg/dl", test="Calcium (Corrected)", hi=10.2,
          exc="ptx"),
        R(id=f"{_m}_pth", std=_s, mode=_m, name="iPTH 150–600 pg/ml (quarterly)", test="PTH", lo=150, hi=600,
          quarterly=True),
        R(id=f"{_m}_alb", std=_s, mode=_m, name="Albumin ≥ 3.5 g/dl", test="Albumin", lo=3.5),
        R(id=f"{_m}_k", std=_s, mode=_m, name="Potassium 3.5–5.5 mmol/l", test="Potassium", lo=3.5, hi=5.5),
        R(id=f"{_m}_cvc", std=_s, mode=_m, name="CVC as primary access", test=None, kind="cvc", target=_cvc,
          better="down"),
        R(id=f"{_m}_miss", std=_s, mode=_m, name="Missing lab tests", test=None, kind="missing", target=.025,
          better="down"),
    ]
    if _m == "HDF":
        RULES.append(R(id="HDF_conv", std=_s, mode="HDF", name="HDF sessions with convection volume ≥ 23 L",
                       test=None, kind="conv", lo=23, target=.90))

CORE = ("Hemoglobin", "Albumin", "Phosphorus", "Potassium", "Ferritin", "Transferrin Saturation", "Calcium (Corrected)")
TESTS = sorted({r["test"] for r in RULES if r["test"]} | {"Calcium", "Albumin"})


def _month_bounds(month):
    y, m = map(int, month.split("-"))
    start = dt.date(y, m, 1)
    end = dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)
    q_lo = dt.date(y - (1 if m <= 2 else 0), (m - 3) % 12 + 1, 1)
    return start, end, q_lo


def lab_week(con, month):
    """(monday, sunday) of the month's lab week: the Mon-Sun week with the most patients' Hb draws."""
    start, end, _ = _month_bounds(month)
    weeks = {}
    for d, p, data in con.execute(
            "SELECT r.date, r.pid, r.data FROM records r INDEXED BY ix_rec_kind "
            "WHERE r.kind='lab' AND r.k='Hemoglobin' AND r.date >= ? AND r.date <= ?",
            (start.isoformat(), end.isoformat() + "~")):
        if json.loads(data).get("src") == "scorecard":
            continue
        day = dt.date.fromisoformat(d[:10])
        weeks.setdefault(day - dt.timedelta(days=day.weekday()), set()).add(p)
    if not weeks:
        return None
    mon = max(weeks, key=lambda w: (len(weeks[w]), -w.toordinal()))
    return mon, mon + dt.timedelta(days=6)


def months(con, n=12):
    """Months that have monthly labs (newest first)."""
    out = [r[0] for r in con.execute(
        "SELECT DISTINCT substr(r.date,1,7) m FROM records r INDEXED BY ix_rec_kind "
        "WHERE r.kind='lab' AND r.k='Hemoglobin' AND r.date >= '2015' ORDER BY m DESC LIMIT ?", (n + 2,))]
    return [m for m in out if len(m) == 7 and m <= dt.date.today().strftime("%Y-%m")][:n]


def _access_class(text):
    t = str(text or "").lower()
    if re.search(r"\bavg\b|graft|prosthetic", t):
        return "AVG"
    if re.search(r"\bavf\b|fistula|autogenous", t):
        return "AVF"
    if re.search(r"cvc|catheter|perm ?cath|tunnel|jugular|femoral|subclavian", t):
        return "CVC"
    return None


def _state(rule, v, excl):
    if v is None:
        return "missing"
    ok = (rule["lo"] is None or (v > rule["lo"] if rule["gt"] else v >= rule["lo"])) and \
         (rule["hi"] is None or v <= rule["hi"])
    if ok:
        return "in"
    return "excluded" if _excluded(rule, excl) else "out"


def _excluded(rule, excl):
    e = rule["exc"]
    if not e:
        return False
    if e == "ptx":  # DSQI code 01: parathyroidectomy PERFORMED only
        return "ptx" in excl
    return e in excl


def compute(con, month):
    """Every KPI for one month: 'emr' = calculated from the labs the EMR holds (N7 Result extracts + repeats +
    Al Borg), 'sc' = the same rules on the values in that month's score card workbook (the cross-check)."""
    E.load_canon(con)
    start, end, q_lo = _month_bounds(month)
    lw = lab_week(con, month)
    s_iso, e_iso = start.isoformat(), end.isoformat()

    # --- population: Swidi DB master list, chronic, in the clinic during the month ---
    mfid, _ = E.master_file(con)
    master = {}
    if mfid:
        for p, data in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            master[p] = json.loads(data)
    pop = {}
    for p, r in master.items():
        st = str(r.get("Status") or "").strip().lower()
        if "visit" in st or "guest" in st:
            continue
        joined = E.to_date(r.get("Join"))
        if not joined or joined > e_iso:
            continue
        ended = E.to_date(r.get("End Date"))
        if not st.startswith("active") and (not ended or ended < s_iso):
            continue  # left before this month
        pop[p] = {"pid": p, "name": r.get("Name_(N7)") or p, "days": (start - dt.date.fromisoformat(joined)).days,
                  "db_mod": str(r.get("HDF") or "").strip().upper(), "excl": set(), "vals": {}, "sc": {}}
    if not pop:
        return {"month": month, "lab_week": None, "kpis": [], "patients": 0, "note": "No Swidi DB master list."}
    pids = tuple(pop)
    ph = ",".join("?" * len(pids))

    # --- labs: N7 / Al Borg values (never the score card) + the score card's own values, separately ---
    rows_by, lw_pids = {}, set()
    for p, test, d, data, fid, xd, mt, path in con.execute(
            f"""SELECT r.pid, r.k, r.date, r.data, r.file_id, f.extract_date, f.mtime, f.path
                FROM records r INDEXED BY ix_rec_kind JOIN files f ON f.id=r.file_id
                WHERE r.kind='lab' AND r.date >= ? AND r.date <= ?""", (q_lo.isoformat(), e_iso + "~")):
        if p not in pop or test not in TESTS:
            continue
        rec = json.loads(data)
        if rec.get("src") == "scorecard":
            if d[:7] == month and rec.get("v") is not None:
                pop[p]["sc"][test] = rec["v"]
            continue
        rows_by.setdefault(p, []).append((d, test, rec, fid, path, xd or "", mt or 0))
    # results count from the START of the lab week to the end of that month (owner rule = the score card's
    # 'post repeat'): the lab-week draw, replaced by a later repeat if there is one. For quarterly iPTH the same
    # window in each of the last 3 months. Attendance = a first lab drawn inside the lab week itself.
    windows = {}
    for back in range(3):
        y, mo = start.year, start.month - back
        while mo < 1:
            y, mo = y - 1, mo + 12
        w = lw if back == 0 else lab_week(con, f"{y}-{mo:02d}")
        if w:
            windows[f"{y}-{mo:02d}"] = w[0].isoformat()
    from_week = lambda d: bool(windows.get(d[:7])) and d[:10] >= windows[d[:7]]
    for p, rows in rows_by.items():
        best = {}
        for x in E.pick_labs(rows):
            d, test = x["date"], x["test"]
            if test not in TESTS or x.get("month_only") or not from_week(d):
                continue
            q = next((r for r in RULES if r["test"] == test and r["quarterly"]), None)
            if d[:7] != month and not q:
                continue
            if test in CORE and lw and lw[0].isoformat() <= d[:10] <= lw[1].isoformat():
                lw_pids.add(p)
            rank = (d, x["row"][5], x["row"][6])  # post repeat: the latest result from the lab week on; same day -> newest workbook
            if test not in best or rank > best[test][0]:
                best[test] = (rank, x["v"], d)
        for test, (_, v, d) in best.items():
            pop[p]["vals"][test] = (v, d)
    for P in pop.values():  # corrected Ca when only Ca + albumin were reported (same rule as the chart)
        for src in ("vals", "sc"):
            vv = P[src]
            g = (lambda t: vv[t][0] if src == "vals" and t in vv else vv.get(t) if src == "sc" else None)
            if "Calcium (Corrected)" not in vv and g("Calcium") is not None and g("Albumin") is not None:
                c = round(g("Calcium") + 0.8 * (4 - g("Albumin")), 2)
                vv["Calcium (Corrected)"] = (c, None) if src == "vals" else c

    # --- exclusions active in the month (newest exclusion log for the current month) ---
    log_path, log_date = E.latest_exclusion_log(con)
    current = month >= (log_date or "")[:7]
    for p, data, path in con.execute(
            f"SELECT r.pid, r.data, f.path FROM records r JOIN files f ON f.id=r.file_id "
            f"WHERE r.kind='exclusion' AND r.pid IN ({ph})", pids):
        if current and log_path and path != log_path:
            continue
        e = json.loads(data)
        if (e.get("from") or "") <= e_iso and (not e.get("until") or e["until"] in ("None", "") or e["until"] >= s_iso):
            g = E.exclusion_groups(e)
            txt = f"{e.get('code') or ''} {e.get('text') or ''}".lower()
            if "parathyroidectomy" in txt and re.search(r"perform|done|post", txt):
                g.add("ptx")
            pop[p]["excl"].update(g)
    for p, r in master.items():
        if p in pop:
            if str(r.get("MBD_ex_DMT") or r.get("my exclusion") or "").strip() not in ("", "0"):
                pop[p]["excl"].add("mbd")
            if str(r.get("HB_ex") or "").strip() not in ("", "0"):
                pop[p]["excl"].add("anemia")
            if str(r.get("VAC_DMT") or "").strip() not in ("", "0"):
                pop[p]["excl"].add("vac")

    # --- the month's sessions: modality, post-MAP, IDWG, convection volume ---
    srows = {}
    for p, d, k, data, fid, path, xd, mtime in con.execute(
            f"""SELECT r.pid, r.date, r.k, r.data, f.id, f.path, f.extract_date, f.mtime
                FROM records r INDEXED BY ix_rec_kind JOIN files f ON f.id=r.file_id
                WHERE r.kind='session' AND r.date >= ? AND r.date <= ?""", (s_iso, e_iso + "~")):
        if p in pop:
            srows.setdefault(p, []).append((d, k, json.loads(data), fid, path, xd or "", mtime))
    for p, rs in srows.items():
        ss = E.build_sessions(rs)
        P = pop[p]
        P["sessions"] = ss
        hdf = sum(1 for s in ss if s["m"]["hdf"])
        P["mode"] = "HDF" if hdf * 2 > len(ss) else "HD"
    for P in pop.values():
        if "mode" not in P:
            P["mode"] = "HDF" if P["db_mod"].startswith("HDF") else "HD"
        P.setdefault("sessions", [])

    # --- primary access at month end: newest Access Grading, else Access-on-Machine (never the Swidi DB) ---
    acc = {}
    for p, kind, d, data in con.execute(
            "SELECT r.pid, r.kind, r.date, r.data FROM records r INDEXED BY ix_rec_kind "
            "WHERE r.kind IN ('access_grade','access_machine') AND r.date <= ?", (e_iso + "~",)):
        if p not in pop:
            continue
        rec = json.loads(data)
        txt = next((v for k, v in rec.items() if str(k).strip().lower() in ("access", "access type", "accesstype")
                    and v not in (None, "")), None)
        cls = _access_class(txt)
        if cls:
            key = (d or "", 1 if kind == "access_grade" else 0)
            if p not in acc or key > acc[p][0]:
                acc[p] = (key, cls, txt)
    for p, (_, cls, txt) in acc.items():
        pop[p]["access"], pop[p]["access_txt"] = cls, txt

    # --- each KPI ---
    def eligible(P, rule, sc=False):
        if P["days"] <= rule["days"]:
            return False
        if rule["mode"] and P["mode"] != rule["mode"]:
            return False
        if rule["kind"] in ("lab", "missing"):
            return (bool(P["sc"]) if sc else P["pid"] in lw_pids)
        return True

    out = []
    pth_month = start.month in (3, 6, 9, 12)  # iPTH is a quarterly KPI: reported in Mar, Jun, Sep and Dec only
    for rule in RULES:
        if rule["quarterly"] and not pth_month:
            empty = {"n": 0, "in": 0, "pct": None, "met": None, "needed": 0, "missing": 0, "excluded": 0, "rows": []}
            out.append({**rule, "emr": empty, "sc": empty, "off_month": True})
            continue
        res = {"emr": _calc(rule, [P for P in pop.values() if eligible(P, rule)], False)}
        if rule["kind"] == "lab":
            res["sc"] = _calc(rule, [P for P in pop.values() if eligible(P, rule, True)], True)
        out.append({**{k: v for k, v in rule.items()}, **res})
    repeat_candidates(con, out, month)
    lw_out = [lw[0].isoformat(), lw[1].isoformat()] if lw else None
    return {"month": month, "lab_week": lw_out, "kpis": out, "patients": len(pop),
            "over90": sum(1 for P in pop.values() if P["days"] > 90),
            "over180": sum(1 for P in pop.values() if P["days"] > 180),
            "in_lab_week": len(lw_pids), "has_scorecard": any(P["sc"] for P in pop.values()),
            "not_in_lab_week": sorted(({"pid": P["pid"], "name": P["name"], "days": P["days"]}
                                       for P in pop.values() if P["days"] > 90 and P["pid"] not in lw_pids),
                                      key=lambda x: str(x["name"]).lower())}


def _calc(rule, pts, sc):
    """n (denominator), in-target count, % and the patient list for one KPI."""
    rows, n, n_in = [], 0, 0
    k = rule["kind"]
    for P in pts:
        row = {"pid": P["pid"], "name": P["name"], "days": P["days"], "mode": P["mode"]}
        if k == "lab":
            v = P["sc"].get(rule["test"]) if sc else (P["vals"].get(rule["test"]) or (None, None))[0]
            row["v"], row["state"] = v, _state(rule, v, P["excl"])
        elif k in ("map_avg", "idwg"):
            key = "map_post" if k == "map_avg" else "idwg"
            xs = [s["m"][key] for s in P["sessions"] if s["m"].get(key) is not None]
            v = round(sum(xs) / len(xs), 1) if xs else None
            ok = v is not None and (v <= rule["hi"] if k == "map_avg" else v < rule["hi"])
            row["v"], row["state"] = v, ("missing" if v is None else "in" if ok else "out")
        elif k == "map_sessions":
            xs = [s["m"]["map_post"] for s in P["sessions"] if s["m"].get("map_post") is not None]
            row["v"] = f"{sum(1 for x in xs if x <= 105)}/{len(xs)}"
            row["state"] = "missing" if not xs else "in" if all(x <= 105 for x in xs) else "out"
            row["_n"], row["_in"] = len(xs), sum(1 for x in xs if x <= 105)
        elif k == "conv":
            xs = [s["m"]["tcv"] for s in P["sessions"] if s["m"]["hdf"] and s["m"].get("tcv") is not None]
            row["v"] = f"{sum(1 for x in xs if x >= 23)}/{len(xs)}"
            row["state"] = "missing" if not xs else "in" if all(x >= 23 for x in xs) else "out"
            row["_n"], row["_in"] = len(xs), sum(1 for x in xs if x >= 23)
        elif k in ("access", "cvc", "cvc_pending"):
            a = P.get("access")
            row["v"] = P.get("access_txt") or ""
            if a is None:
                row["state"] = "missing"
            elif k == "access":
                row["state"] = "in" if a in ("AVF", "AVG") else ("excluded" if "vac" in P["excl"] else "out")
            elif k == "cvc":
                row["state"] = "out" if a == "CVC" else "in"
            else:
                row["state"] = "out" if a == "CVC" and "vac" not in P["excl"] else "in"
        elif k == "missing":
            miss = [t for t in ("Hemoglobin", "Albumin", "Phosphorus", "Potassium", "Calcium (Corrected)")
                    if (P["sc"].get(t) if sc else (P["vals"].get(t) or (None,))[0]) is None]
            row["v"] = ", ".join(miss)
            row["state"] = "out" if miss else "in"
        rows.append(row)
    if k in ("map_sessions", "conv"):
        n = sum(r.get("_n", 0) for r in rows)
        n_in = sum(r.get("_in", 0) for r in rows)
    elif k == "access":  # VAC-excluded patients leave the denominator
        n = sum(1 for r in rows if r["state"] in ("in", "out"))
        n_in = sum(1 for r in rows if r["state"] == "in")
    elif k in ("cvc", "cvc_pending", "missing"):  # share of patients that are 'out' (lower is better)
        known = [r for r in rows if r["state"] != "missing"]
        n, n_in = len(known), sum(1 for r in known if r["state"] == "out")
    else:
        n = sum(1 for r in rows if r["state"] in ("in", "out"))
        n_in = sum(1 for r in rows if r["state"] == "in")
    pct = n_in / n if n else None
    t = rule["target"]
    met = None if pct is None or t is None else (pct >= t if rule["better"] == "up" else pct <= t)
    needed = 0
    if t and n and rule["better"] == "up" and not met:
        needed = max(0, math.ceil(t * n - 1e-9) - n_in)
    for r in rows:
        r.pop("_n", None), r.pop("_in", None)
    return {"n": n, "in": n_in, "pct": pct, "met": met, "needed": needed,
            "missing": sum(1 for r in rows if r["state"] == "missing"),
            "excluded": sum(1 for r in rows if r["state"] == "excluded"), "rows": rows}


def _in_range(rule, v):
    return v is not None and (rule["lo"] is None or (v > rule["lo"] if rule["gt"] else v >= rule["lo"])) and \
        (rule["hi"] is None or v <= rule["hi"])


def _gap(rule, v):
    """How far outside the range, as a share of the range's own size (0 = at the edge)."""
    if v is None:
        return None
    lo, hi = rule["lo"], rule["hi"]
    width = (hi - lo) if lo is not None and hi is not None else abs(lo or hi or 1) * .2
    d = (lo - v) if lo is not None and v < lo else (v - hi) if hi is not None and v > hi else 0
    return round(d / (width or 1), 2)


def repeat_candidates(con, kpis, month):
    """For each lab KPI that misses its target this month: the OUT patients that are not excluded (so a repeat can
    still count), each with their own repeat history for that test over the past 12 months - in how many months a
    first out-of-range result was repeated, and in how many of those the repeat came back in range - ranked by
    that success rate, then by how close the current value is to the range."""
    start, _, _ = _month_bounds(month)
    since = dt.date(start.year - 1, start.month, 1).isoformat()
    want = {}  # (pid, test) -> [kpi rows]
    for k in kpis:
        if k["kind"] != "lab" or k["emr"]["met"] is not False or not k["emr"]["needed"]:
            continue
        for r in k["emr"]["rows"]:
            if r["state"] == "out":
                want.setdefault((r["pid"], k["test"]), []).append(k)
    if not want:
        return
    pids = sorted({p for p, _ in want})
    tests = sorted({t for _, t in want})
    hist = {}  # (pid, test) -> {month: [(date, v)]}
    for i in range(0, len(pids), 400):
        chunk = pids[i:i + 400]
        for p, test, d, data in con.execute(
                f"""SELECT r.pid, r.k, r.date, r.data FROM records r WHERE r.kind='lab' AND r.pid IN ({','.join('?' * len(chunk))})
                    AND r.k IN ({','.join('?' * len(tests))}) AND r.date >= ? AND r.date < ?""",
                (*chunk, *tests, since, f"{month}-01")):
            rec = json.loads(data)
            if (p, test) not in want or rec.get("src") == "scorecard" or rec.get("v") is None or rec.get("month"):
                continue
            hist.setdefault((p, test), {}).setdefault(d[:7], set()).add((d[:10], rec["v"]))
    for k in kpis:
        if k["kind"] != "lab" or k["emr"]["met"] is not False or not k["emr"]["needed"]:
            continue
        cands = []
        for r in k["emr"]["rows"]:
            if r["state"] != "out":
                continue
            rep = ok = 0
            for mo, vals in (hist.get((r["pid"], k["test"])) or {}).items():
                vals = sorted(vals)
                if len({d for d, _ in vals}) < 2 or _in_range(k, vals[0][1]):
                    continue  # no repeat that month, or the first result was already in range
                rep += 1
                ok += 1 if _in_range(k, vals[-1][1]) else 0
            rate = ok / rep if rep else None
            cands.append({"pid": r["pid"], "name": r["name"], "v": r["v"], "gap": _gap(k, r["v"]),
                          "repeats": rep, "in_after": ok, "rate": rate,
                          "likely": (rate is not None and rate >= .5) or (rep == 0 and (_gap(k, r["v"]) or 9) <= .1)})
        cands.sort(key=lambda c: (-(c["rate"] if c["rate"] is not None else -1) if c["repeats"] else 0.5,
                                  c["gap"] if c["gap"] is not None else 9))
        cands.sort(key=lambda c: (not c["likely"]))
        k["repeat"] = {"needed": k["emr"]["needed"], "candidates": cands}


def summary(result):
    """The month without patient lists (for the multi-month trend)."""
    return {"month": result["month"], "lab_week": result["lab_week"], "has_scorecard": result.get("has_scorecard"),
            "kpis": {k["id"]: {"emr": {x: k["emr"][x] for x in ("n", "in", "pct", "met")},
                               **({"sc": {x: k["sc"][x] for x in ("n", "in", "pct", "met")}} if "sc" in k else {})}
                     for k in result["kpis"]}}
