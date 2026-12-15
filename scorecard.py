"""Monthly KPI score card (MOH + DaVita BALANCED DSQI + DaVita Interstellar HD / HDF), computed from the
EMR's own N7 data and cross-checked against the clinic's monthly score card workbooks.

Rules (owner, 2026-12-01), modelled on 'Score card 2026 - mode_current.xlsx' sheet '>90 (MAIN) post_rep':
  * Patients: the Swidi DB master list only (no guests / visitors), in the clinic that month.
  * Days in clinic are counted from the 1st of the month: > 90 days for every KPI, except the MOH KPIs whose
    definition says 180 days (corrected Ca, phosphorus, iPTH, albumin): > 180 days.
  * Lab week = the Monday-Sunday week of the month with the most haemoglobin draws (the clinic draws monthly
    labs in one week). A patient counts only if their labs were drawn in that week.
  * The value is 'post repeat': results count from the start of the lab week, and a later repeat replaces the
    lab-week result. MOH: repeats count up to the END OF THE MONTH. DaVita (DSQI / Interstellar): repeats count
    only up to the SUNDAY of the lab week. iPTH is quarterly (reported Mar / Jun / Sep / Dec): the same window
    in each of the last 3 months, latest result wins.
  * MAP / IDWG (owner rules): DSQI post-MAP = every session of the month of the >90-day patients who attended
    the lab week; MOH MAP = each lab-week attender's average post-MAP over all sessions of the month; MOH IDWG = each
    patient's average IDWG over their first 3 lab-week sessions, IDWG = (pre-weight - post-weight of the PREVIOUS
    session) / dry weight of the session itself x 100 (the first lab-week session uses the session before the lab
    week); average < 4 % in target, 4 % or more out.
  * An exclusion only removes a patient who is OUT of target (in-target excluded patients still count),
    except vascular-access KPIs, where VAC-excluded patients leave the denominator (MOH wording).
  * The score card column for a past month applies the same rules to the values in that month's score card
    workbook (src 'scorecard'), so the two can be compared side by side.
"""
import datetime as dt
import os
import json
import math
import re

import analytics
import emr_core as E

# kind: lab (one value per patient) | map_sessions (per session) | map_avg / idwg (per-patient average of the
# month's sessions) | access (AVF/AVG share) | cvc / cvc_pending (CVC share, lower is better) |
# conv (HDF sessions >= 23 L) | missing (share of lab-week patients with a missing core lab, lower is better)
R = lambda **k: {"lo": None, "hi": None, "gt": False, "days": 90, "exc": None, "target": None, "better": "up",
                 "mode": None, "kind": "lab", "quarterly": False, "den": None, "exc_all": False, **k}
# Exclusions, targets and denominators follow the score card's '>90 (MAIN) post_rep' tab formulas (cell cited):
#   exc 'anemia' = any Hb exclusion ('Hb exc' column), 'dv010' = only DVEXCLUSION_010 (Hb > 12 without ESA, the text
#   the DaVita formulas SEARCH for), 'mbd' = any BMD exclusion ('PTH exc' column), 'ptx' = only "Parathyroidectomy
#   performed"; an exclusion removes a patient only when OUT of range (exc_all=True: whatever the value).  den='all': the formula's denominator counts
#   every patient (ID<>""), so a missing result counts as not in target; otherwise only patients with a result.
RULES = [
    # ---- MOH ----
    R(id="m_hb", std="MOH", name="Hemoglobin 10–12 g/dl", test="Hemoglobin", lo=10, hi=12, exc="anemia", target=.85),
    # X8 (owner, 2026-12-15): an Hb exclusion removes the patient only when OUT of 10-12; in range counts as in target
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
    R(id="m_alb", std="MOH", name="Albumin > 3.5 g/dl (>180 d)", test="Albumin", lo=3.5, gt=True, days=180, target=.85,
      den="all"),  # X9
    # ---- DaVita (score card 'davita' rows) ----
    R(id="d_hb", std="DSQI", name="Hemoglobin 10–12 g/dl", test="Hemoglobin", lo=10, hi=12, exc="dv010", target=.82),  # X4 (only patients with an Hb)
    R(id="d_map", std="DSQI", name="Post-MAP ≤ 105 (all sessions of the month)", test=None, kind="map_sessions", hi=105,
      target=.80),
    R(id="d_ferr", std="DSQI", name="Ferritin 200–600 ng/ml", test="Ferritin", lo=200, hi=600, exc="dv010", target=.60,
      den="all"),  # X5
    R(id="d_tsat", std="DSQI", name="TSAT 20–50 %", test="Transferrin Saturation", lo=20, hi=50, target=.82),  # X15
    R(id="d_pth", std="DSQI", name="iPTH 150–600 pg/ml (quarterly)", test="PTH", lo=150, hi=600, exc="ptx", target=.75,
      quarterly=True),  # X17
    R(id="d_alb", std="DSQI", name="Albumin ≥ 3.5 g/dl", test="Albumin", lo=3.5, target=.95),  # X14
    R(id="d_k", std="DSQI", name="Potassium 3.5–5.5 mmol/l", test="Potassium", lo=3.5, hi=5.5, target=.85),  # X16
    R(id="d_cca", std="DSQI", name="Corrected Ca ≤ 10.2 mg/dl", test="Calcium (Corrected)", hi=10.2, target=.85),  # X19
    R(id="d_po4", std="DSQI", name="Phosphorus ≤ 5.5 mg/dl", test="Phosphorus", hi=5.5, target=.85),  # X20
    R(id="d_cvcp", std="DSQI", name="Pending CVC (CVC, no VAC exclusion)", test=None, kind="cvc_pending", target=.05,
      better="down"),
]
# HD block (X29-X49) / HDF block (X55-X74) of the post_rep tab
for _m, _ktv, _po4, _cvc, _alb in (("HD", .92, .82, .28, .85), ("HDF", .95, .80, .09, .95)):
    _s = f"Interstellar {_m}"
    RULES += [
        R(id=f"{_m}_hb", std=_s, mode=_m, name="Hemoglobin 10–12 g/dl", test="Hemoglobin", lo=10, hi=12, exc="dv010",
          target=.80),  # X30 / X56 (only patients with an Hb)
        R(id=f"{_m}_ktv", std=_s, mode=_m, name="Kt/V ≥ 1.3", test="Kt/V", lo=1.3, target=_ktv),  # X33 / X59
        R(id=f"{_m}_po4", std=_s, mode=_m, name="Phosphorus ≤ 5.5 mg/dl", test="Phosphorus", hi=5.5, target=_po4),  # X35 / X67
        R(id=f"{_m}_tsat", std=_s, mode=_m, name="TSAT 20–50 %", test="Transferrin Saturation", lo=20, hi=50,
          target=.82),  # X41 / X62 - no exclusion in the formula
        R(id=f"{_m}_cca", std=_s, mode=_m, name="Corrected Ca ≤ 10.2 mg/dl", test="Calcium (Corrected)", hi=10.2,
          exc="ptx", target=.85),  # X43 / X71: 'exc performed'
        R(id=f"{_m}_pth", std=_s, mode=_m, name="iPTH 150–600 pg/ml (quarterly)", test="PTH", lo=150, hi=600,
          exc="ptx", quarterly=True),  # X40 / X66: 'exc: performed'
        R(id=f"{_m}_alb", std=_s, mode=_m, name="Albumin ≥ 3.5 g/dl", test="Albumin", lo=3.5, target=_alb),  # X37 / X65
        R(id=f"{_m}_k", std=_s, mode=_m, name="Potassium 3.5–5.5 mmol/l", test="Potassium", lo=3.5, hi=5.5,
          target=.85),  # X39 / X64
        R(id=f"{_m}_cvc", std=_s, mode=_m, name="CVC as primary access", test=None, kind="cvc", target=_cvc,
          better="down"),
        R(id=f"{_m}_miss", std=_s, mode=_m, name="Missing lab tests", test=None, kind="missing", target=.025,
          better="down"),
    ]
    if _m == "HDF":
        RULES.append(R(id="HDF_conv", std=_s, mode="HDF", name="HDF sessions with convection volume ≥ 23 L",
                       test=None, kind="conv", lo=23, target=.90))

DESC = {
    "m_hb": "Patients >90 days with Hb 10–12 g/dl ÷ all >90-day lab-week patients with an Hb result. Any Hb (anemia) exclusion takes the patient out, in range or not. Target 85 %.",
    "m_ktv": "Patients >90 days with Kt/V ≥ 1.4 ÷ all >90-day patients with a lab-week Kt/V.",
    "m_idwg": "Patients >90 days whose average IDWG over their 3 lab-week sessions (Mon–Wed–Sat or Tue–Thu–Sun) is below 4 % (4 % or more = out of target). IDWG = (pre-weight − post-weight of the previous session) ÷ dry weight of the session itself × 100; Monday uses Saturday's post-weight and Monday's dry weight.",
    "m_map": "Patients >90 days who attended the lab week, whose average post-dialysis MAP over their sessions in the lab week (Mon–Sun) is ≤ 105 mmHg (105.1 is out). MAP = (systolic + 2 × diastolic) ÷ 3.",
    "m_avf": "Patients >90 days whose primary access (newest Access Grading / Access-on-Machine) is an AVF or AVG ÷ all >90-day patients, VAC-excluded patients left out.",
    "m_cca": "Patients >180 days with corrected Ca 8.42–10 mg/dl ÷ all >180-day patients with a result (BMD exclusion removes out-of-range only).",
    "m_po4": "Patients >180 days with phosphorus 2.5–5.5 mg/dl ÷ all >180-day patients with a result (BMD exclusion removes out-of-range only).",
    "m_pth": "Quarterly (Mar, Jun, Sep, Dec). Patients >180 days with iPTH 150–600 pg/ml ÷ all >180-day patients with an iPTH in the last 3 months (BMD exclusion removes out-of-range only).",
    "m_alb": "Patients >180 days with albumin > 3.5 g/dl (35 g/l) ÷ all >180-day lab-week patients (a missing albumin counts as not in target). No exclusion.",
    "d_hb": "Patients >90 days with Hb 10–12 g/dl ÷ all >90-day lab-week patients with an Hb result (repeats up to the lab-week Sunday). Only exclusion code 010 (Hb > 12 without ESA) removes an out-of-range patient.",
    "d_tsat": "Patients >90 days with TSAT 20–50 % ÷ all with a lab-week TSAT (repeats up to the lab-week Sunday). No exclusion.",
    "d_cca": "Patients >90 days with corrected Ca ≤ 10.2 mg/dl ÷ all with a result (repeats up to the lab-week Sunday). No exclusion.",
    "d_po4": "Patients >90 days with phosphorus ≤ 5.5 mg/dl ÷ all with a result (repeats up to the lab-week Sunday). No exclusion.",
    "d_map": "All sessions of the month of the >90-day patients who attended the lab week: sessions with post-MAP ≤ 105 ÷ all their sessions.",
    "d_ferr": "Patients >90 days with ferritin 200–600 ng/ml ÷ all >90-day lab-week patients (a missing ferritin counts as not in target; repeats up to the lab-week Sunday). Only exclusion code 010 (Hb > 12 without ESA) removes an out-of-range patient.",
    "d_pth": "Quarterly. Patients >90 days with iPTH 150–600 pg/ml ÷ all >90-day patients with an iPTH; only 'parathyroidectomy performed' removes an out-of-range patient.",
    "d_alb": "Patients >90 days with albumin ≥ 3.5 g/dl ÷ all >90-day patients with a lab-week albumin (repeats up to the lab-week Sunday).",
    "d_k": "Patients >90 days with potassium 3.5–5.5 mmol/l ÷ all >90-day patients with a lab-week potassium (repeats up to the lab-week Sunday).",
    "d_cvcp": "Patients >90 days on a CVC with no active VAC exclusion ÷ all >90-day patients with a known access. Lower is better.",
    "hb": "{m} patients >90 days with Hb 10–12 g/dl ÷ all {m} >90-day lab-week patients with an Hb result (repeats up to the lab-week Sunday). Only exclusion code 010 (Hb > 12 without ESA) removes an out-of-range patient.",
    "ktv": "{m} patients >90 days with Kt/V ≥ 1.3 ÷ all {m} >90-day patients with a lab-week Kt/V.",
    "po4": "{m} patients >90 days with phosphorus ≤ 5.5 mg/dl ÷ all {m} >90-day patients with a lab-week phosphorus.",
    "tsat": "{m} patients >90 days with TSAT 20–50 % ÷ all with a lab-week TSAT. No exclusion.",
    "ferr": "{m} patients >90 days with ferritin 200–600 ng/ml ÷ all with a lab-week ferritin (only exclusion code 010 removes an out-of-range patient).",
    "cca": "{m} patients >90 days with corrected Ca ≤ 10.2 mg/dl ÷ all with a result ('parathyroidectomy performed' removes out-of-range only).",
    "pth": "Quarterly. {m} patients >90 days with iPTH 150–600 pg/ml ÷ all with an iPTH in the last 3 months; only 'parathyroidectomy performed' removes an out-of-range patient.",
    "alb": "{m} patients >90 days with albumin ≥ 3.5 g/dl ÷ all with a lab-week albumin.",
    "k": "{m} patients >90 days with potassium 3.5–5.5 mmol/l ÷ all with a lab-week potassium.",
    "cvc": "{m} patients >90 days with a CVC as primary access ÷ all {m} >90-day patients with a known access. Lower is better.",
    "miss": "{m} lab-week patients >90 days missing Hb, albumin, phosphorus, potassium or corrected Ca ÷ all {m} lab-week patients. Lower is better.",
    "conv": "HDF sessions of the month with convection volume (UF + substitution) ≥ 23 L ÷ all HDF sessions of >90-day HDF patients.",
}
for _r in RULES:
    _key = _r["id"] if _r["id"] in DESC else _r["id"].split("_", 1)[1]
    _r["desc"] = DESC.get(_key, "").format(m=_r["mode"] or "")

# rows filled BLACK in the post_rep tab = no longer required in the score (owner, 2026-12-01): still calculated,
# hidden by default, kept for future use (the KPI tab has a switch to show them)
NOT_REQUIRED = {"d_hb", "d_tsat", "d_cca", "d_po4"} |{f"{m}_{k}" for m in ("HD", "HDF")
                                               for k in ("tsat", "cca", "pth", "alb", "k", "cvc", "miss")}
for _r in RULES:
    _r["hidden"] = _r["id"] in NOT_REQUIRED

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
    if rule.get("exc_all") and _excluded(rule, excl):
        return "excluded"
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


LAST = {}  # month -> {"pop", "lw_pids"} of the newest compute() (actions.py)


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
                  "db_mod": str(r.get("HDF") or "").strip().upper(), "excl": set(), "vals": {}, "vals_dv": {}, "sc": {}}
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
    windows = {}  # month -> (lab-week Monday, lab-week Sunday)
    for back in range(3):
        y, mo = start.year, start.month - back
        while mo < 1:
            y, mo = y - 1, mo + 12
        w = lw if back == 0 else lab_week(con, f"{y}-{mo:02d}")
        if w:
            windows[f"{y}-{mo:02d}"] = (w[0].isoformat(), w[1].isoformat())
    for p, rows in rows_by.items():
        best = {"vals": {}, "vals_dv": {}}  # MOH: repeats to month end; DaVita: repeats to the lab-week Sunday
        for x in E.pick_labs(rows):
            d, test = x["date"], x["test"]
            w = windows.get(d[:7])
            if test not in TESTS or x.get("month_only") or not w or d[:10] < w[0]:
                continue
            q = next((r for r in RULES if r["test"] == test and r["quarterly"]), None)
            if d[:7] != month and not q:
                continue
            if test in CORE and lw and lw[0].isoformat() <= d[:10] <= lw[1].isoformat():
                lw_pids.add(p)
                if not pop[p].get("draw") or d[:10] < pop[p]["draw"]:
                    pop[p]["draw"] = d[:10]
            rank = (d, x["row"][5], x["row"][6])  # post repeat: latest result wins; same day -> newest workbook
            first = pop[p].setdefault("first", {})  # the month's original value (Excel extract)
            if d[:7] == month and (test not in first or d[:10] < first[test][0][0][:10]
                                   or (d[:10] == first[test][0][0][:10] and rank > first[test][0])):
                first[test] = (rank, x["v"])
            for key, ok in (("vals", True), ("vals_dv", d[:10] <= w[1])):
                if ok and (test not in best[key] or rank > best[key][test][0]):
                    best[key][test] = (rank, x["v"], d)
        for key in ("vals", "vals_dv"):
            for test, (_, v, d) in best[key].items():
                pop[p][key][test] = (v, d)
    # a test with no N7 / Al Borg result this month: the month's score card value, as the chart does
    # (e.g. Sept 2026: 7 patients' Hb is missing from the N7 Result extract but is in the score card)
    for P in pop.values():
        for test, v in P["sc"].items():
            for key in ("vals", "vals_dv"):
                if test not in P[key] and v is not None:
                    P[key][test] = (v, f"{month}-01")
    # corrected Ca, as the score card does it: Ca + 0.8 x (4 - albumin) when albumin < 4, else Ca itself.
    # N7 reports 'Calcium (Corrected)' only with the first draw, so when Ca or albumin was REPEATED later
    # (or no corrected value exists) it is recalculated from the latest Ca and the latest albumin.
    corr = lambda ca, alb: round(ca + 0.8 * (4 - alb), 2) if alb < 4 else ca
    for P in pop.values():
        for src in ("vals", "vals_dv"):
            vv = P[src]
            ca, alb, cc = vv.get("Calcium"), vv.get("Albumin"), vv.get("Calcium (Corrected)")
            if ca and alb and ca[0] is not None and alb[0] is not None:
                if cc is None or not cc[1] or max(ca[1] or "", alb[1] or "") > cc[1]:
                    vv["Calcium (Corrected)"] = (corr(ca[0], alb[0]), max(ca[1] or "", alb[1] or ""))
        vv = P["sc"]  # the score card's own values: same rule when it has no corrected column
        if "Calcium (Corrected)" not in vv and vv.get("Calcium") is not None and vv.get("Albumin") is not None:
            vv["Calcium (Corrected)"] = corr(vv["Calcium"], vv["Albumin"])

    # --- exclusions: the month's own N7 'Active exclusions log' (owner rules 2026-12-02) ---
    # Source: the logs UPLOADED in the KPI tab for this month (filed by their 'Printed on' date); a month without
    # uploads uses the full exclusion logs found on the share. A partial list (one section, < 10 patients) never counts.
    #  * anemia / VAC / DSQI: the latest log printed from the 1st of the month to the lab-week Sunday, exclusions
    #    valid during the lab week. None -> those KPIs show no result and the tab asks for the log.
    #  * MOH bone KPIs (Ca, PO4, iPTH): BMD exclusions - mostly non-compliance (DVEXCLUSION_004) - are added during
    #    the month and the MOH report counts them to month end: the NEWEST log of the month, exclusions valid in it.
    ups = uploaded_logs(month)
    cands = ups if ups else [l for l in share_logs(con) if l["date"][:10] <= e_iso]
    win_hi = lw[1].isoformat() if lw else e_iso
    in_window = [l for l in cands if s_iso <= l["date"][:10] <= win_hi]
    in_month = [l for l in cands if s_iso <= l["date"][:10] <= e_iso]
    log, log_bmd = (in_window[-1] if in_window else None), (in_month[-1] if in_month else None)
    late = None
    if ups:
        # uploads are a deliberate choice for THIS month (uploaded while it was selected), whatever their print date
        # (e.g. the 29-10 log, unchanged since, uploaded for November). MOH bone: the newest of them. Anemia / VAC /
        # DSQI: one printed in the window; else the one printed soonest after the lab week; else the newest printed
        # before the month. Only exclusions valid during the lab week count (see 'valid' below).
        log_bmd = ups[-1]
        if log is None:
            after = [l for l in ups if l["date"][:10] > win_hi]
            before = [l for l in ups if l["date"][:10] < s_iso]
            if after:
                log, late = after[0], "after"
            elif before:
                log, late = before[-1], "before"
    need_log, need_bmd_log = log is None, log_bmd is None
    info = lambda l: {"file": l["file"], "date": l["date"], "source": l["source"],
                      "late": late if l is log else None} if l else None
    log_used, bmd_log_used = info(log), info(log_bmd)
    x_lo, x_hi = (lw[0].isoformat(), win_hi) if lw else (s_iso, e_iso)
    exc_rows = []  # the exclusions this month's KPIs use (the Exclusions view)

    def valid(e, lo, hi):
        return (e.get("from") or "") <= hi and (not e.get("until") or e["until"] in ("None", "") or e["until"] >= lo)
    for which, L in (("window", log), ("bmd", log_bmd)):
        for e in (L["rows"] if L else []):
            p = e.get("pid")
            if p not in pop:
                continue
            if which == "bmd":
                if not (valid(e, s_iso, e_iso) and "mbd" in E.exclusion_groups(e)):
                    continue
                g = {"mbd"}
            else:
                if not valid(e, x_lo, x_hi):
                    continue
                g = row_groups(e) - {"mbd"}  # 'mbd' comes only from the month's newest log
                if not g:
                    continue
            pop[p]["excl"].update(g)
            exc_rows.append({"pid": p, "name": pop[p]["name"], "code": e.get("code"), "text": e.get("text"),
                             "type": _exc_type(e), "from": e.get("from"), "until": e.get("until"), "log": which})
    # exclusions added directly in the EMR (KPI tab). They stand in until the N7 log catches up: once a log for this
    # month is printed / uploaded AFTER the exclusion was added, that log decides (has it -> the log's copy counts;
    # does not -> it no longer counts and shows as replaced). BMD: valid in the month; the others: in the lab week.
    manual_replaced = []
    for e in manual_list():
        p = e.get("pid")
        if p not in pop:
            continue
        g = row_groups(e)
        used, by = set(), None
        if "mbd" in g and valid(e, s_iso, e_iso):
            if _newer_log(log_bmd, e):
                by = log_bmd
            else:
                used.add("mbd")
        rest = g - {"mbd"}
        if rest and valid(e, x_lo, x_hi):
            if _newer_log(log, e):
                by = by or log
            else:
                used |= rest
        row = {"pid": p, "name": pop[p]["name"], "code": e.get("code"), "text": e.get("text"), "type": _exc_type(e),
               "from": e.get("from"), "until": e.get("until"), "log": "manual", "id": e.get("id"), "added": e.get("added")}
        if used:
            pop[p]["excl"].update(used)
            exc_rows.append(row)
        elif by:
            manual_replaced.append({**row, "replaced_by": {"file": by["file"], "date": by["date"]}})

    # --- the month's sessions: modality, post-MAP, IDWG, convection volume ---
    srows = {}
    pre_iso = (start - dt.timedelta(days=14)).isoformat()
    for p, d, k, data, fid, path, xd, mtime in con.execute(
            f"""SELECT r.pid, r.date, r.k, r.data, f.id, f.path, f.extract_date, f.mtime
                FROM records r INDEXED BY ix_rec_kind JOIN files f ON f.id=r.file_id
                WHERE r.kind='session' AND r.date >= ? AND r.date <= ?""", (pre_iso, e_iso + "~")):
        if p in pop:
            srows.setdefault(p, []).append((d, k, json.loads(data), fid, path, xd or "", mtime))
    lw_lo, lw_hi = (lw[0].isoformat(), lw[1].isoformat()) if lw else ("9", "0")
    for p, rs in srows.items():
        every = sorted(E.build_sessions(rs), key=lambda s: (s["date"], s.get("start") or ""))
        ss = [s for s in every if s["date"] >= s_iso]
        P = pop[p]
        P["sessions"] = ss
        P["lw_sess"] = [s for s in ss if lw_lo <= s["date"][:10] <= lw_hi]
        # IDWG (owner rule, 2026-12-02): the patient's first 3 lab-week sessions (Mon-Wed-Sat or Tue-Thu-Sun);
        # each = (pre-weight of the session - post-weight of the session before it) / DRY weight of the session
        # itself x 100 - e.g. Monday: (pre Mon - post Sat) / dry Mon, not dry Sat
        idwg = []
        for i, s in enumerate(every):
            if not (lw_lo <= s["date"][:10] <= lw_hi) or i == 0:
                continue
            if len(idwg) == 3:
                break
            pre, prev_post, dry = E.num(s.get("pre_wt")), E.num(every[i - 1].get("post_wt")), E.num(s.get("dry_wt"))
            if pre is not None and prev_post is not None and dry:
                idwg.append((pre - prev_post) / dry * 100)
        P["lw_idwg"] = idwg
        on_draw = [s for s in ss if P.get("draw") and s["date"][:10] == P["draw"]]
        basis = on_draw[:1] or P["lw_sess"] or ss  # mode at the time of the labs, as the score card
        P["mode"] = "HDF" if sum(1 for s in basis if s["m"]["hdf"]) * 2 > len(basis) else "HD"
    # modality for the HD / HDF KPIs (owner, 2026-12-02): an uploaded list for this month wins; else the Swidi DB
    # 'HDF' column as it was at the lab week (saved history of the DB, see mode_history); else the session on the
    # lab draw day (above), for patients the DB has no mode for.
    upl = mode_upload(month)
    hist = mode_history(con, master, mfid)
    when = lw[1].isoformat() if lw else e_iso
    mode_src = {"upload": 0, "swidi": 0, "sessions": 0}
    for P in pop.values():
        m = (upl or {}).get("modes", {}).get(P["pid"])
        if m:
            P["mode"], src = m, "upload"
        else:
            m = _mode_at(hist.get(P["pid"]), when)
            if m:
                P["mode"], src = m, "swidi"
            else:
                P["mode"], src = P.get("mode") or ("HDF" if P["db_mod"].startswith("HDF") else "HD"), "sessions"
        P["mode_src"] = src
        mode_src[src] += 1
    for P in pop.values():
        P.setdefault("sessions", [])
        P.setdefault("lw_sess", [])
        P.setdefault("lw_idwg", [])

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

    # dialysed in another clinic (owner, 2026-12-10): everyone with lab-week labs counts, until the treatment log of
    # the lab day is in (sessions for a good share of the patients that day). Then a patient with no session here at
    # all in the lab week (or the day before the labs: a result can be dated the day it was reported) is left out.
    away = set()
    if lw and lw_pids:
        days = {p: {str(s["date"])[:10] for s in pop[p]["sessions"]} for p in lw_pids}
        on_day = {}
        for ds in days.values():
            for d in ds:
                on_day[d] = on_day.get(d, 0) + 1
        week_lo, week_hi = lw[0].isoformat(), lw[1].isoformat()
        for p in lw_pids:
            draw = pop[p].get("draw")
            if draw and on_day.get(draw, 0) >= 0.25 * len(lw_pids):  # about half the patients dialyse on any day
                before = (dt.date.fromisoformat(draw) - dt.timedelta(days=1)).isoformat()
                # any session here during the lab week (e.g. came back after labs done elsewhere) -> counted
                if not any(week_lo <= d <= week_hi for d in days[p]) and before not in days[p]:
                    away.add(p)
        lw_pids -= away

    # a repeated pre / post BUN is a Kt/V repeat (owner, 2026-12-10): the later result replaces the earlier one
    # (MOH to month end, DaVita to the lab-week Sunday), like every other repeat
    if lw:
        for p in lw_pids:
            P = pop[p]
            got = _bun_ktv(con, P, lw[0].isoformat(), e_iso)
            if not got or got[0][0] > lw[1].isoformat():
                continue
            first = P.setdefault("first", {})
            if "Kt/V" not in first:
                first["Kt/V"] = ((got[0][0], "", 0), got[0][1])
            for d, v in got[1:]:
                for key, ok in (("vals", True), ("vals_dv", d <= lw[1].isoformat())):
                    if ok and d > str((P[key].get("Kt/V") or (None, ""))[1])[:10]:
                        P[key]["Kt/V"] = (v, d)
    # no reported Kt/V: Daugirdas from the lab-week pre / post BUN and that day's session (owner, 2026-12-10)
    if lw:
        week = (lw[0].isoformat(), lw[1].isoformat())
        for p in lw_pids:
            P = pop[p]
            if "Kt/V" not in P["vals"]:
                v = _lab_week_ktv(con, P, week)
                if v is not None:
                    d = P["first"]["Kt/V"][0][0]
                    P["vals"]["Kt/V"] = (v, d)
                    P["vals_dv"].setdefault("Kt/V", (v, d))

    # --- each KPI ---
    def eligible(P, rule, sc=False):
        if P["days"] <= rule["days"]:
            return False
        if rule["mode"] and P["mode"] != rule["mode"]:
            return False
        if rule["kind"] in ("lab", "missing"):
            return (bool(P["sc"]) if sc else P["pid"] in lw_pids)
        if rule["kind"] in ("map_sessions", "map_avg", "idwg"):  # only patients who attended the lab week
            return P["pid"] in lw_pids
        return True

    import actions  # (it imports this module, so not at the top)
    asked = actions.requested_repeats(con, lw[0] if lw else start, end)  # the urgent-lab tracker's requests
    out = []
    pth_month = start.month in (3, 6, 9, 12)  # iPTH is a quarterly KPI: reported in Mar, Jun, Sep and Dec only
    for rule in RULES:
        if rule["quarterly"] and not pth_month:
            empty = {"n": 0, "in": 0, "pct": None, "met": None, "needed": 0, "missing": 0, "excluded": 0, "rows": []}
            out.append({**rule, "emr": empty, "sc": empty, "off_month": True})
            continue
        res = {"emr": _calc(rule, [P for P in pop.values() if eligible(P, rule)], False)}
        if rule["kind"] == "lab":  # how many of its patients have a repeat result back, and how many are now in
            src, done, now_in, req_back = "vals" if rule["std"] == "MOH" else "vals_dv", 0, 0, 0
            tests = ("Calcium", "Albumin") if rule["test"] == "Calcium (Corrected)" else (rule["test"],)
            for r in res["emr"]["rows"]:
                P = pop[r["pid"]]
                first, final = (P.get("first") or {}).get(rule["test"]), P[src].get(rule["test"])
                if first and final and str(final[1])[:10] > str(first[0][0])[:10]:
                    done += 1
                    now_in += r["state"] == "in"
                    req_back += any((r["pid"], t) in asked for t in tests)
            res["emr"]["repeats"], res["emr"]["repeats_in"] = done, now_in
            res["emr"]["requested"] = sum(1 for r in res["emr"]["rows"] if any((r["pid"], t) in asked for t in tests))
            res["emr"]["req_back"] = req_back  # requested repeats whose result is already back
        if rule["kind"] == "lab":
            res["sc"] = _calc(rule, [P for P in pop.values() if eligible(P, rule, True)], True)
        out.append({**{k: v for k, v in rule.items()}, **res})
    repeat_candidates(con, out, month)
    bmd = bmd_exclusion_plan(out, pop, lw_pids)
    lw_out = [lw[0].isoformat(), lw[1].isoformat()] if lw else None
    removes = {}  # pid -> the KPIs an exclusion actually takes the patient out of this month
    for k in out:
        for r in k["emr"].get("rows") or []:
            if r.get("state") == "excluded":
                removes.setdefault(r["pid"], []).append(f"{k['std']} {k['name']}")
    for x in exc_rows:
        x["removes"] = removes.get(x["pid"], [])
    # the Action view (actions.py) builds on these exact internals - population, post-repeat values, lab-week
    # attendance - so it never recalculates anything differently (not sent to the window: sets, sessions)
    LAST[month] = {"pop": pop, "lw_pids": lw_pids}
    off = official_moh(con, month)  # past months: the official MOH report's own result is the one shown
    for k in out:
        if off and k["id"] in off["kpis"]:
            k["official"] = {**off["kpis"][k["id"]], "file": off["file"]}
    return {"month": month, "lab_week": lw_out, "kpis": out, "patients": len(pop), "bmd_plan": bmd,
            "exclusion_log": log_used, "official_file": off["file"] if off else None,
            "need_exclusion_log": {"from": s_iso, "to": win_hi} if need_log else None,
            "exclusions": exc_rows, "exclusion_source": "upload" if ups else "share", "manual_replaced": manual_replaced,
            "exclusion_uploads": [{"id": l["id"], "file": l["file"], "date": l["date"], "uploaded": l["uploaded"],
                                   "patients": len({r["pid"] for r in l["rows"]})} for l in ups],
            "mode_source": mode_src, "mode_upload": {k: upl[k] for k in ("file", "uploaded", "patients")} if upl else None,
            "bmd_exclusion_log": bmd_log_used, "need_bmd_log": {"from": s_iso, "to": e_iso} if need_bmd_log else None,
            "over90": sum(1 for P in pop.values() if P["days"] > 90),
            "over180": sum(1 for P in pop.values() if P["days"] > 180),
            # the patients the lab / MAP / IDWG KPIs actually use: > 90 (> 180) days AND labs in the lab week
            "over90_lw": sum(1 for P in pop.values() if P["days"] > 90 and P["pid"] in lw_pids),
            "over180_lw": sum(1 for P in pop.values() if P["days"] > 180 and P["pid"] in lw_pids),
            "in_lab_week": len(lw_pids), "has_scorecard": any(P["sc"] for P in pop.values()),
            "not_in_lab_week": sorted(({"pid": P["pid"], "days": P["days"],
                                        "name": f'{P["name"]} (dialysed elsewhere)' if P["pid"] in away else P["name"]}
                                       for P in pop.values() if P["days"] > 90 and P["pid"] not in lw_pids),
                                      key=lambda x: str(x["name"]).lower()),
            # lab-week attenders with fewer than 3 sessions in the lab week (owner, 2026-12-14): sessions done + missed
            "few_sessions": sorted(({"pid": P["pid"], "days": P["days"], "name": P["name"], "mode": P.get("mode"),
                                     "done": len(P.get("lw_sess") or []), "missed": 3 - len(P.get("lw_sess") or [])}
                                    for P in pop.values()
                                    if P["days"] > 90 and P["pid"] in lw_pids and len(P.get("lw_sess") or []) < 3),
                                   key=lambda x: (-x["missed"], str(x["name"]).lower()))}


SHEET_COLS = [("Hb", "Hemoglobin"), ("TSAT", "Transferrin Saturation"), ("Ferritin", "Ferritin"), ("Kt/V", "Kt/V"),
              ("Corr. Ca", "Calcium (Corrected)"), ("PO4", "Phosphorus"), ("PTH", "PTH"), ("Albumin", "Albumin"),
              ("K", "Potassium")]


def _bun_ktv(con, P, lo, hi):
    """[(date, Kt/V)] for every pre + post BUN draw from lo to hi, each with that day's own dialysis session
    (Daugirdas). The same two values saved again under a later date are a copy, not a repeat."""
    bun = {}
    for test, d, data in con.execute("SELECT k, date, data FROM records WHERE pid=? AND kind='lab' AND k IN "
                                     "('BUN','BUN (post)') AND date >= ? AND date <= ?", (P["pid"], lo, hi + "~")):
        bun.setdefault(d[:10], {})[test] = json.loads(data).get("v")
    out, seen = [], set()
    for d in sorted(bun):
        pair = (bun[d].get("BUN"), bun[d].get("BUN (post)"))
        # that day's session; if the treatment log for it was not extracted, a session ONE day away (day before
        # first) - never a more distant one (owner, 2026-12-13)
        day = dt.date.fromisoformat(d)
        s = None
        for off in (0, -1, 1):
            want = (day + dt.timedelta(days=off)).isoformat()
            s = next((s for s in P.get("sessions") or [] if str(s["date"])[:10] == want), None)
            if s:
                break
        if pair in seen or not s:
            continue
        v = E.ktv_daugirdas(pair[0], pair[1], s.get("time"), s.get("uf"), s.get("post_wt"))
        if v is not None:
            seen.add(pair)
            out.append((d, v))
    return out


def _lab_week_ktv(con, P, lw):
    """The lab-week draw's Kt/V."""
    got = _bun_ktv(con, P, lw[0], lw[1])
    return got[0][1] if got else None


def export_xlsx(con, res, path):
    """Labs only: one row per patient, each lab's first value of the month with its repeat beside it,
    coloured by the KPI rule (MOH first): green in target, red out, yellow excluded."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    last, lw = LAST[res["month"]], res.get("lab_week")
    rules = sorted((r for r in RULES if r["kind"] == "lab"), key=lambda r: r["std"] != "MOH")
    look = {"in": ("C6EFCE", "006100"), "out": ("FFC7CE", "9C0006"), "excluded": ("FFEB9C", "9C5700")}
    pts = sorted((P for P in last["pop"].values() if P["days"] > 90 and P["pid"] in last["lw_pids"]),
                 key=lambda P: str(P["name"]).lower())
    table = []
    for P in pts:
        cells = {}
        for _, test in SHEET_COLS:
            final = P["vals"].get(test)
            first = (P.get("first") or {}).get(test)
            a, b = (first[1], None) if first else ((final or (None,))[0], None)
            if first and final and str(final[1])[:10] > str(first[0][0])[:10]:
                b = final[0]
            if test == "Kt/V" and a is None and lw:
                a = _lab_week_ktv(con, P, lw)
            cells[test] = (a, b)
        table.append((P, cells))
    cols = []  # (heading, test, 0 = first value / 1 = repeat)
    for head, test in SHEET_COLS:
        cols.append((head, test, 0))
        if any(c[test][1] is not None for _, c in table):
            cols.append((head + " rep", test, 1))
    edge = Side(style="thin", color="808080")
    box = Border(left=edge, right=edge, top=edge, bottom=edge)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Labs " + res["month"]
    ws.append(["Patient", "ID"] + [h for h, _, _ in cols])
    for P, cells in table:
        ws.append([P["name"], str(P["pid"])] + [cells[t][i] for _, t, i in cols])
        for j, (_, test, i) in enumerate(cols, 3):
            v = cells[test][i]
            rule = next((r for r in rules if r["test"] == test and r["mode"] in (None, P["mode"])), None)
            if rule and isinstance(v, (int, float)):
                bg, fg = look[_state(rule, v, P["excl"])]
                c = ws.cell(ws.max_row, j)
                c.fill, c.font = PatternFill("solid", fgColor=bg), Font(color=fg)
    for row in ws.iter_rows():
        for c in row:
            c.border = box
            c.alignment = Alignment(horizontal="left" if c.column == 1 else "center")
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
    for i, w in enumerate([34, 13] + [9] * len(cols), 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    wb.save(path)


def _calc(rule, pts, sc):
    """n (denominator), in-target count, % and the patient list for one KPI."""
    rows, n, n_in = [], 0, 0
    k = rule["kind"]
    for P in pts:
        row = {"pid": P["pid"], "name": P["name"], "days": P["days"], "mode": P["mode"]}
        if k == "lab":
            src = "vals" if rule["std"] == "MOH" else "vals_dv"
            v = P["sc"].get(rule["test"]) if sc else (P[src].get(rule["test"]) or (None, None))[0]
            row["v"], row["state"] = v, _state(rule, v, P["excl"])
        elif k in ("map_avg", "idwg"):
            # MAP (owner rule, 2026-12-14): lab-week attenders, average of the post-MAP of the sessions INSIDE the lab week
            # only (Monday-Sunday); no cutting - 105.1 is OUT, the average is kept to one decimal. IDWG average cut to
            # one decimal
            if k == "map_avg":
                xs = [s["m"]["map_post"] for s in P["lw_sess"] if s["m"].get("map_post") is not None]
                v = round(sum(xs) / len(xs), 1) if xs else None
            else:
                xs = P["lw_idwg"]
                v = math.floor(sum(xs) / len(xs) * 10) / 10 if xs else None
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
                    if (P["sc"].get(t) if sc else (P["vals_dv"].get(t) or (None,))[0]) is None]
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
    else:  # den='all' (score card formula counts every patient): a missing result counts as not in target
        n = sum(1 for r in rows if r["state"] in ("in", "out") or (rule.get("den") == "all" and r["state"] == "missing"))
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
    that success rate, then by how close the current value is to the range. A past repeat counts the way that KPI
    counts repeats: MOH any time in the month after the lab week started, DaVita only up to the lab-week Sunday."""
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
    weeks = {}  # month -> its lab week (Mon, Sun), for the history windows

    def window(mo, davita):
        """Repeat window of a past month, as the KPI counts it: MOH from the lab-week Monday to month end,
        DaVita only from the lab-week Monday to its Sunday."""
        if mo not in weeks:
            w = lab_week(con, mo)
            weeks[mo] = (w[0].isoformat(), w[1].isoformat()) if w else None
        w = weeks[mo]
        if not w:
            return None
        return (w[0], w[1] if davita else f"{mo}-31")

    for k in kpis:
        if k["kind"] != "lab" or k["emr"]["met"] is not False or not k["emr"]["needed"] or k.get("hidden"):
            continue  # each list belongs to its own KPI (HD / HDF lists hold only that modality's patients)
        davita = k["std"] != "MOH"
        cands = []
        for r in k["emr"]["rows"]:
            if r["state"] != "out":
                continue
            rep = ok = 0
            for mo, vals in (hist.get((r["pid"], k["test"])) or {}).items():
                w = window(mo, davita)
                vals = sorted(v for v in vals if w and w[0] <= v[0] <= w[1])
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


BMD_KPIS = ("m_cca", "m_po4", "m_pth")


def bmd_exclusion_plan(kpis, pop, lw_pids):
    """Suggested BMD (non-compliance) exclusions for the MOH bone KPIs. One BMD exclusion covers corrected Ca,
    phosphorus and iPTH together, and an exclusion removes a patient only from the tests where they are OUT of
    range - so the best candidates are patients (>180 days, lab-week, not yet BMD-excluded) who are out on all
    three, then two, then one. Candidates are taken in that order (ties: the out KPIs that miss target first)
    until every MOH bone KPI that misses its target would reach it. iPTH outside Mar/Jun/Sep/Dec still counts
    toward the 'out on 3' preference (the exclusion lasts), but not toward this month's target."""
    K = {k["id"]: k for k in kpis}
    state = {}  # pid -> {kpi: (state, value)}
    for kid in BMD_KPIS:
        for r in K[kid]["emr"]["rows"]:
            state.setdefault(r["pid"], {})[kid] = (r["state"], r["v"])
    if K["m_pth"].get("off_month"):  # not a PTH month: use the latest iPTH of the last 3 months for the preference
        rule = K["m_pth"]
        for P in pop.values():
            v = (P["vals"].get("PTH") or (None,))[0]
            if P["days"] > rule["days"] and P["pid"] in lw_pids and v is not None:
                st = "in" if _in_range(rule, v) else ("excluded" if "mbd" in P["excl"] else "out")
                state.setdefault(P["pid"], {})["m_pth"] = (st, v)
    failing = {kid: {"in": K[kid]["emr"]["in"], "n": K[kid]["emr"]["n"], "target": K[kid]["target"]}
               for kid in BMD_KPIS if K[kid]["emr"]["met"] is False and not K[kid].get("off_month")}
    cands = []
    for p, ks in state.items():
        if "mbd" in pop[p]["excl"]:
            continue
        outs = [k for k, (st, _) in ks.items() if st == "out"]
        if outs:
            cands.append({"pid": p, "name": pop[p]["name"], "days": pop[p]["days"], "out": outs,
                          "values": {k: v for k, (_, v) in ks.items()},
                          "helps": [k for k in outs if k in failing]})
    cands.sort(key=lambda c: (-len(c["out"]), -len(c["helps"]), str(c["name"]).lower()))
    # simulate: exclude candidates one by one until every failing bone KPI reaches its target
    sim = {k: dict(v) for k, v in failing.items()}
    met = lambda k: sim[k]["n"] and sim[k]["in"] / sim[k]["n"] >= sim[k]["target"]
    plan = []
    for c in cands:
        if all(met(k) for k in sim):
            break
        if not any(k in sim and not met(k) for k in c["out"]):
            continue
        for k in c["out"]:
            if k in sim:
                sim[k]["n"] -= 1  # excluded + out of range -> leaves the denominator
        plan.append(c["pid"])
    after = {k: {"in": v["in"], "n": v["n"], "pct": v["in"] / v["n"] if v["n"] else None} for k, v in sim.items()}
    return {"failing": list(failing), "plan": plan, "after": after, "candidates": cands,
            "reached": all(met(k) for k in sim) if sim else True}


# --- the official MOH External report ('Clinic_KPIs_MOH' sheet), owner rule 2026-12-02: for a month that has one,
# the KPI tab shows the report's own MOH results; months without one (the current month) are calculated
# (from 19-11-2026 on from the Al Borg labs). The report's row label -> our KPI id (first match wins).
OFFICIAL_ROWS = [("kt/v", "m_ktv"), ("interdialytic weight gain", "m_idwg"), ("mean arterial pressure", "m_map"),
                 ("hemoglobin", "m_hb"), ("corrected calcium", "m_cca"),
                 ("phosphorus", "m_po4"), ("ipth", "m_pth"), ("albumin", "m_alb"), ("total (avf & avg)", "m_avf")]
_official_cache = {}


def _read_official(path):
    """(month 'YYYY-MM', {kpi id: {'pct', 'label'}}) of one MOH External report, or None. Read-only."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if "Clinic_KPIs_MOH" not in wb.sheetnames:
            return None
        rows = list(wb["Clinic_KPIs_MOH"].iter_rows(max_row=60, max_col=3, values_only=True))
    finally:
        wb.close()
    when = rows[0][1] if rows and len(rows[0]) > 1 else None
    if not hasattr(when, "year"):
        return None
    kpis = {}
    for r in rows[1:]:
        label, v = str(r[0] or "").strip(), r[1] if len(r) > 1 else None
        if not label or not isinstance(v, (int, float)) or isinstance(v, bool) or not 0 <= v <= 1:
            continue
        kid = next((k for key, k in OFFICIAL_ROWS if key in label.lower()), None)
        if kid and kid not in kpis:
            kpis[kid] = {"pct": float(v), "label": label}
    return f"{when.year}-{when.month:02d}", kpis


_OFFICIAL_DISK = os.path.join(E.DATA_DIR, "official_moh_cache.json")  # survives restarts: the share is slow


def _official_disk():
    if not _official_cache:
        try:
            with open(_OFFICIAL_DISK, encoding="utf-8") as f:
                for path, mtime, got in json.load(f):
                    _official_cache[(path, mtime)] = tuple(got) if got else None
        except (OSError, ValueError, TypeError):
            pass


def official_moh(con, month):
    """The newest MOH External report on the share for this month: {'file', 'kpis'}, or None."""
    _official_disk()
    n0 = len(_official_cache)
    try:
        return _official_moh(con, month)
    finally:
        if len(_official_cache) != n0:
            try:
                with open(_OFFICIAL_DISK + ".tmp", "w", encoding="utf-8") as f:
                    json.dump([[p, m, g] for (p, m), g in _official_cache.items()], f)
                os.replace(_OFFICIAL_DISK + ".tmp", _OFFICIAL_DISK)
            except OSError:
                pass


def _official_moh(con, month):
    best = None
    for path, mtime in con.execute("SELECT path, mtime FROM files WHERE status IN ('ok','copy') AND ext IN ('.xlsx','.xlsm') "
                                   "AND lower(path) LIKE '%external report%'"):
        key = (path, mtime)
        if key not in _official_cache:
            try:
                _official_cache[key] = _read_official(path)
            except Exception:  # open in Excel / unreadable: try again next time
                continue
        got = _official_cache[key]
        if got and got[0] == month and got[1] and (best is None or mtime > best[0]):
            best = (mtime, path, got[1])
    return {"file": os.path.basename(best[1]), "kpis": best[2]} if best else None


# --- exclusion logs: uploaded in the KPI tab (owner, 2026-12-02) or found on the share ----------------------------
EXC_DIR = os.path.join(E.DATA_DIR, "exclusion_logs")  # <YYYY-MM>/<upload stamp>__<file name>; never on the share
_log_cache = {}


def _exc_type(e):
    g = set(LEGACY_KINDS[e["kind"]]) if e.get("kind") in LEGACY_KINDS else E.exclusion_groups(e)
    return " / ".join(n for k, n in (("anemia", "Anemia"), ("mbd", "BMD"), ("vac", "VAC")) if k in g) or "Other"


def _full_log(rows):
    """A whole N7 'Active exclusions log' (>= 10 patients, at least two of VAC / anemia / BMD), not a partial list."""
    groups = set()
    for r in rows:
        groups |= E.exclusion_groups(r)
    return len({r["pid"] for r in rows}) >= 10 and len(groups & {"vac", "anemia", "mbd"}) >= 2


def _rows_of(path):
    recs, _, printed = E.parse_spreadsheet(path, os.path.splitext(path)[1].lower())
    return [{"pid": r[0], **r[4]} for r in recs if r[1] == "exclusion" and isinstance(r[4], dict)], printed


def _parse_log(path):
    key = (path, os.path.getmtime(path))
    if key not in _log_cache:
        _log_cache[key] = _rows_of(path)
    return _log_cache[key]


def uploaded_logs(month=None):
    """The uploaded logs (one month, or all), oldest first: {id, file, date (printed on), uploaded, source, rows}."""
    out = []
    if not os.path.isdir(EXC_DIR):
        return out
    for m in sorted(os.listdir(EXC_DIR)):
        d = os.path.join(EXC_DIR, m)
        if not os.path.isdir(d) or (month and m != month):
            continue
        for f in sorted(os.listdir(d)):
            try:
                rows, printed = _parse_log(os.path.join(d, f))
            except Exception:
                continue
            stamp, _, name = f.partition("__")
            out.append({"id": f"{m}/{f}", "file": name or f, "date": printed or f"{m}-01", "uploaded": stamp,
                        "source": "upload", "rows": rows})
    return sorted(out, key=lambda l: (l["date"], l["uploaded"]))


def share_logs(con):
    """The full N7 exclusion logs found on the share, oldest first (same shape as uploaded_logs)."""
    out = []
    for fid, path, xd in con.execute(
            """SELECT id, path, extract_date FROM files WHERE kinds LIKE '%exclusion%' AND nrec > 20
               AND status IN ('ok', 'copy') AND lower(path) LIKE '%exclusion%' AND lower(path) NOT LIKE '%score%'
               AND extract_date IS NOT NULL ORDER BY extract_date, mtime""").fetchall():
        rows = [{"pid": p, **json.loads(d)} for p, d in
                con.execute("SELECT pid, data FROM records WHERE kind='exclusion' AND file_id=?", (fid,))]
        if _full_log(rows):
            out.append({"id": f"share:{fid}", "file": os.path.basename(path), "date": xd, "uploaded": "",
                        "source": "share", "rows": rows})
    return out


def save_upload(name, raw, month=None):
    """Check and keep an uploaded N7 'Active exclusions log' for the month selected in the KPI tab (else the month
    of its 'Printed on' date). Its exclusions count for that month only where their valid dates say so."""
    ext = os.path.splitext(name or "")[1].lower()
    if ext not in (".xlsx", ".xlsm", ".xls"):
        raise ValueError("Upload the N7 exclusion log as an Excel file (.xlsx).")
    os.makedirs(EXC_DIR, exist_ok=True)
    tmp = os.path.join(EXC_DIR, "_incoming" + ext)
    with open(tmp, "wb") as f:
        f.write(raw)
    try:
        try:
            rows, printed = _rows_of(tmp)
        except Exception:  # not an Excel file / damaged
            raise ValueError("This file could not be read as Excel. Upload the N7 'Active exclusions log' as N7 saved it.")
        if not rows:
            raise ValueError("No exclusions found in this file. Upload the N7 'Active exclusions log' export.")
        if not printed:
            raise ValueError("The 'Printed on' line at the top of the N7 export is missing - upload the file as N7 "
                             "saved it (its print date decides which exclusions were active).")
        if not _full_log(rows):
            raise ValueError("This looks like part of a log only. Upload the full N7 'Active exclusions log' "
                             "(selected patients: active current month).")
        month = month if re.fullmatch(r"\d{4}-\d{2}", str(month or "")) else printed[:7]
        d = os.path.join(EXC_DIR, month)
        os.makedirs(d, exist_ok=True)
        safe = re.sub(r"[^\w .()-]", "_", os.path.basename(name))[:80]
        same = None
        for f in os.listdir(d):  # the same file uploaded again for this month: keep the copy already there
            try:
                with open(os.path.join(d, f), "rb") as old:
                    if old.read() == raw:
                        same = f
                        break
            except OSError:
                pass
        if not same:
            os.replace(tmp, os.path.join(d, f"{dt.datetime.now():%Y%m%d-%H%M%S}__{safe}"))
        return {"month": month, "printed": printed, "file": safe, "patients": len({r["pid"] for r in rows})}
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# exclusions added in the EMR itself (owner, 2026-12-02) - kept in the EMR's data folder, N7 is not changed
MANUAL = os.path.join(EXC_DIR, "manual.json")
def row_groups(e):
    """Exclusion groups of one log row or EMR-added exclusion, with the DSQI-only flags: 'ptx' = parathyroidectomy
    PERFORMED (DVEXCLUSION_001), 'dv010' = Hb > 12 without ESA (DVEXCLUSION_010)."""
    if e.get("kind") in LEGACY_KINDS:  # added before the N7-code dropdown
        return set(LEGACY_KINDS[e["kind"]])
    g = set(E.exclusion_groups(e))
    code = str(e.get("code") or "").upper().replace(" ", "")
    txt = f"{code} {e.get('text') or ''}".lower()
    if re.search(r"exclusion_?0*1(?!\d)", code.lower()) or ("parathyroidectomy" in txt and re.search(r"perform|done|post", txt)):
        g.add("ptx")
    if re.search(r"exclusion_?0*10(?!\d)", code.lower()) or "haemoglobin above 12" in txt or "hemoglobin above 12" in txt:
        g.add("dv010")  # the only exclusion DaVita applies to anemia KPIs
    return g


LEGACY_KINDS = {"anemia": ("anemia",), "dv010": ("anemia", "dv010"), "bmd": ("mbd",), "ptx": ("mbd", "ptx"),
                "vac": ("vac",)}


def _newer_log(L, e):
    """True when log L was printed / uploaded after the EMR-added exclusion e (so the log decides)."""
    if not L:
        return False
    added = str(e.get("added") or "")
    d = str(L.get("date") or "")[:10]
    if d > added[:10]:
        return True
    return d == added[:10] and bool(L.get("uploaded")) and L["uploaded"][:13] >= added[:16].replace("-", "").replace(" ", "-").replace(":", "")


def exclusion_options(logs):
    """Every exclusion code in the N7 logs with its N7 text and type, for the dropdown (most used text per code)."""
    seen = {}
    for l in logs:
        for r in l["rows"]:
            code = str(r.get("code") or "").strip().upper()
            if not code:
                continue
            t = seen.setdefault(code, {})
            t[str(r.get("text") or "").strip()] = t.get(str(r.get("text") or "").strip(), 0) + 1
    out = []
    for code, texts in seen.items():
        text = max(texts, key=texts.get)
        out.append({"code": code, "text": text, "type": _exc_type({"code": code, "text": text})})
    order = {"Anemia": 0, "BMD": 1, "VAC": 2}
    return sorted(out, key=lambda o: (order.get(o["type"], 9), o["code"]))


def manual_list():
    try:
        with open(MANUAL, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return []


def _manual_save(items):
    os.makedirs(EXC_DIR, exist_ok=True)
    tmp = MANUAL + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(items, f, indent=1)
    os.replace(tmp, MANUAL)


def manual_add(pid, code, text, start, until=None, kind=None):
    if not E.ID_RE.fullmatch(str(pid or "")):
        raise ValueError("Choose a patient.")
    code = str(code or "").strip().upper()[:40]
    if not code:
        raise ValueError("Choose the exclusion from the list.")
    start, until = E.to_date(start), E.to_date(until) if until else None
    if not start:
        raise ValueError("Enter the date the exclusion is valid from.")
    if until and until < start:
        raise ValueError("'Valid until' is before 'valid from'.")
    item = {"id": f"m{dt.datetime.now():%Y%m%d%H%M%S%f}", "pid": str(pid), "code": code,
            "text": str(text or "").strip()[:300], "from": start, "until": until,
            "added": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
    if kind in LEGACY_KINDS:  # 'Other - not in the list': the type chosen for it decides
        item["kind"] = kind
    if not row_groups(item):
        raise ValueError("This code is not an anemia, BMD or VAC exclusion.")
    items = manual_list()
    items.append(item)
    _manual_save(items)
    return item


def manual_delete(item_id):
    items = manual_list()
    keep = [x for x in items if x.get("id") != item_id]
    if len(keep) == len(items):
        raise ValueError("No such exclusion.")
    _manual_save(keep)


def delete_upload(log_id):
    p = os.path.normpath(os.path.join(EXC_DIR, str(log_id)))
    if not p.startswith(os.path.normpath(EXC_DIR) + os.sep) or not os.path.isfile(p):
        raise ValueError("No such uploaded log.")
    os.remove(p)


# ---- modality (HD / HDF) per month (owner, 2026-12-02) ----
# The Swidi DB keeps only today's mode, so every time the KPIs are calculated the DB's 'HDF' column is added to a
# history (date of the DB file -> mode, only when it changed); a month uses the mode the DB had at its lab week.
# A list uploaded for a month (ID + mode columns) replaces the DB for that month.
MODE_DIR = os.path.join(E.DATA_DIR, "modality")  # history.json + <YYYY-MM>.json uploads; never on the share
MODE_HIST = os.path.join(MODE_DIR, "swidi_history.json")


def _norm_mode(v):
    t = str(v or "").strip().upper()
    return "HDF" if t.startswith("HDF") or t in ("OL-HDF", "OLHDF") else "HD" if t.startswith("HD") else None


def _write_json(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, indent=1)
    os.replace(tmp, path)


def mode_history(con, master, mfid):
    """pid -> [[date, mode], ...] oldest first; the current Swidi DB is added (dated by its file) when it changed."""
    try:
        with open(MODE_HIST, encoding="utf-8") as f:
            hist = json.load(f)
    except (OSError, ValueError):
        hist = {}
    if mfid and master:
        row = con.execute("SELECT mtime FROM files WHERE id=?", (mfid,)).fetchone()
        day = dt.date.fromtimestamp(row[0]).isoformat() if row and row[0] else dt.date.today().isoformat()
        changed = False
        for p, r in master.items():
            m = _norm_mode(r.get("HDF"))
            if not m:
                continue
            h = hist.setdefault(p, [])
            if not h or (h[-1][1] != m and day > h[-1][0]):
                h.append([day, m])
                changed = True
        if changed:
            _write_json(MODE_HIST, hist)
    return hist


def _mode_at(h, day):
    """Mode the Swidi DB had on 'day': the newest entry on or before it; before the history starts, its oldest one."""
    if not h:
        return None
    best = [m for d, m in h if d <= day]
    return best[-1] if best else h[0][1]


def mode_upload(month):
    try:
        with open(os.path.join(MODE_DIR, f"{month}.json"), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError, TypeError):
        return None


def save_mode_upload(name, raw, month):
    """An Excel / CSV list of the patients' mode in the month's lab week: a column with the 10-digit ID and a column
    whose header says mode / modality / HDF (values HD or HDF). Replaces the Swidi DB mode for that month."""
    if not re.fullmatch(r"\d{4}-\d{2}", str(month or "")):
        raise ValueError("Choose the month first.")
    ext = os.path.splitext(name or "")[1].lower()
    if ext not in (".xlsx", ".xlsm", ".csv"):
        raise ValueError("Upload the list as Excel (.xlsx) or CSV.")
    os.makedirs(MODE_DIR, exist_ok=True)
    tmp = os.path.join(MODE_DIR, "_incoming" + ext)
    with open(tmp, "wb") as f:
        f.write(raw)
    try:
        sheets = []
        if ext == ".csv":
            import csv
            with open(tmp, encoding="utf-8-sig", errors="replace", newline="") as f:
                sheets.append(list(csv.reader(f)))
        else:
            import openpyxl
            try:
                wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
            except Exception:
                raise ValueError("This file could not be read as Excel.")
            sheets = [list(ws.iter_rows(values_only=True)) for ws in wb.worksheets]
            wb.close()
        modes = {}
        for rows in sheets:
            for hi, hdr in enumerate(rows[:15]):  # header = a row with a mode column; the ID column found from the data
                names = [str(c or "").strip().lower() for c in hdr]
                mc = next((i for i, n in enumerate(names) if n in ("mode", "modality", "hdf", "hd/hdf", "treatment mode",
                                                                   "dialysis mode", "type")), None)
                if mc is None:
                    continue
                for r in rows[hi + 1:]:
                    pid = next((m.group(0) for c in r for m in [E.ID_RE.search(str(c or "").split(".")[0])] if m), None)
                    m = _norm_mode(r[mc] if mc < len(r) else None)
                    if pid and m:
                        modes[pid] = m
                break
        if not modes:
            raise ValueError("No patients found. The file needs the patient ID and a column named 'mode' (HD or HDF).")
        item = {"file": os.path.basename(name)[:80], "uploaded": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "patients": len(modes), "modes": modes}
        _write_json(os.path.join(MODE_DIR, f"{month}.json"), item)
        return {"month": month, "file": item["file"], "patients": len(modes),
                "hdf": sum(1 for m in modes.values() if m == "HDF"), "hd": sum(1 for m in modes.values() if m == "HD")}
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def delete_mode_upload(month):
    p = os.path.join(MODE_DIR, f"{month}.json")
    if not re.fullmatch(r"\d{4}-\d{2}", str(month or "")) or not os.path.isfile(p):
        raise ValueError("No uploaded modality list for this month.")
    os.remove(p)


def exclusion_history(con, month):
    """Every exclusion log (share + uploads), what changed in each log of the month against the log before it,
    and per patient and code: valid from / until, first and last log it appears in, active in the newest log."""
    logs = sorted(share_logs(con) + uploaded_logs(), key=lambda l: (l["date"], l["uploaded"]))
    names = {}
    mfid, _ = E.master_file(con)
    if mfid:
        for p, d in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            names[p] = json.loads(d).get("Name_(N7)") or p

    def key(r):
        return r["pid"], str(r.get("code") or r.get("text") or "")

    def item(r):
        return {"pid": r["pid"], "name": names.get(r["pid"], r["pid"]), "code": r.get("code"), "text": r.get("text"),
                "type": _exc_type(r), "from": r.get("from"), "until": r.get("until")}
    changes, prev, hist = [], None, {}
    for l in logs:
        cur = {key(r): r for r in l["rows"]}
        if l["date"][:7] == month:
            changes.append({"file": l["file"], "date": l["date"], "source": l["source"], "uploaded": l["uploaded"],
                            "prev": {"file": prev[0]["file"], "date": prev[0]["date"]} if prev else None,
                            "added": [item(cur[k]) for k in cur if prev and k not in prev[1]],
                            "removed": [item(prev[1][k]) for k in prev[1] if k not in cur] if prev else []})
        for k, r in cur.items():
            h = hist.setdefault(k, {**item(r), "first_seen": l["date"], "logs": 0})
            h["last_seen"] = l["date"]
            h["until"] = r.get("until") or h.get("until")
            h["logs"] += 1
        prev = (l, cur)
    newest = set(prev[1]) if prev else set()
    for k, h in hist.items():
        h["active"] = k in newest
        h["source"] = "N7 log"
    today = dt.date.today().isoformat()
    newest_log = prev[0] if prev else None
    for e in manual_list():
        replaced = _newer_log(newest_log, e)
        h = {**item(e), "first_seen": e.get("added", "")[:10], "last_seen": "", "logs": 0,
             "source": f"added in EMR · replaced by {newest_log['file']}" if replaced else "added in EMR",
             "id": e.get("id"), "active": not replaced and (not e.get("until") or e["until"] >= today)}
        hist[("manual", e.get("id"))] = h
        if (e.get("added") or "")[:7] == month:
            changes.append({"file": "Added in the EMR", "date": e.get("added", "")[:10], "source": "manual",
                            "uploaded": e.get("added", ""), "prev": None, "added": [h], "removed": []})
    return {"logs": [{"file": l["file"], "date": l["date"], "source": l["source"],
                      "patients": len({r["pid"] for r in l["rows"]})} for l in logs][-40:],
            "newest": {"file": prev[0]["file"], "date": prev[0]["date"]} if prev else None,
            "changes": changes, "options": exclusion_options(logs),
            "history": sorted(hist.values(), key=lambda h: (str(h["name"]).lower(), h["first_seen"]))}


def summary(result):
    """The month without patient lists (for the multi-month trend)."""
    return {"month": result["month"], "lab_week": result["lab_week"], "has_scorecard": result.get("has_scorecard"),
            "need_exclusion_log": result.get("need_exclusion_log"), "need_bmd_log": result.get("need_bmd_log"),
            "kpis": {k["id"]: {"emr": {x: k["emr"][x] for x in ("n", "in", "pct", "met")},
                               **({"sc": {x: k["sc"][x] for x in ("n", "in", "pct", "met")}} if "sc" in k else {}),
                               **({"official": k["official"]} if "official" in k else {})}
                     for k in result["kpis"]}}
