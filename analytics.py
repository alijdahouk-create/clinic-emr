"""HDF-quality and BP/MAP analytics - a faithful port of Dr Hossam's two Excel workbooks.

Every metric here reproduces the exact formula from those workbooks (cell references given in comments),
so the EMR shows the same numbers the doctor's sheets do - nothing is re-defined or re-thresholded. The
raw inputs all come straight from the treatment-log session the EMR already ingests (see emr_core.emit):
    mod, uf (mL), sub_vol (L), time (min), dry_wt, pre_wt, post_wt, gain (%), ektv,
    pre_sys, pre_dia, post_sys, post_dia
One source of truth: chart() attaches metrics() to every session for the per-patient panels, and the
clinic-wide rollups call the very same functions - so a per-patient number can never drift from the
house-wide one.

HDF workbook  -> Treatment_log_clinic cols AD:BF, HDF_Per_Patient, Fluid_Balance, Weekly_Time,
                 Modality_Mismatch, HDF_Dashboard, stat archive.
BP  workbook  -> Treatment_log_clinic cols AD:AJ, Patient_BP_Report, High_PostMAP_Review,
                 AntiHTN_Keywords, DDI_Pairs.
"""

# ---- reference tables (copied verbatim from the BP workbook; no patient data) --------------------

# AntiHTN_Keywords tab: keyword matched anywhere in the medication text (case-insensitive) -> class.
# A medication whose name contains "CREAM" is treated as topical and never classed (ReadMe / v6 note).
ANTIHTN_KEYWORDS = [
    ("PRIL", "ACE Inhibitor"), ("ZESTRIL", "ACE Inhibitor (Lisinopril)"),
    ("SARTAN", "ARB"), ("ARBITEN", "ARB (Telmisartan)"), ("ATACAND", "ARB (Candesartan)"),
    ("APROVEL", "ARB (Irbesartan)"), ("DIOVAN", "ARB (Valsartan)"), ("IRBETEL", "ARB (Irbesartan)"),
    ("SORTIVA", "ARB (Losartan)"), ("TABUVAN", "ARB (Valsartan)"),
    ("OLOL", "Beta-Blocker"), ("CONCOR", "Beta-Blocker (Bisoprolol)"),
    ("LOPRESOR", "Beta-Blocker (Metoprolol)"), ("CARVIDOL", "Beta-Blocker (Carvedilol)"),
    ("DIPINE", "Calcium Channel Blocker"), ("ADALAT", "CCB (Nifedipine)"),
    ("AMLOPINE", "CCB (Amlodipine)"), ("CARDEX", "CCB (Amlodipine)"), ("NORVASC", "CCB (Amlodipine)"),
    ("COVERAM", "ACEI/CCB Combo (Perindopril/Amlodipine)"),
    ("ALDOMET", "Central Alpha-Agonist (Methyldopa)"), ("METHYLDOPA", "Central Alpha-Agonist"),
    ("CLONIDINE", "Central Alpha-Agonist"), ("HYDRALAZINE", "Vasodilator"),
    ("ZOSIN", "Alpha-Blocker (Doxazosin/Prazosin)"), ("CARDURA", "Alpha-Blocker (Doxazosin)"),
    ("LASIX", "Loop Diuretic (Furosemide)"), ("DIUSEMIDE", "Loop Diuretic (Furosemide)"),
    ("FUROSEMIDE", "Loop Diuretic"),
]

# DDI_Pairs tab: if a patient is on a medication of Class A and one of Class B, surface the note.
# Matched on the broad class family (text before the first "(").
DDI_PAIRS = [
    ("ACE Inhibitor", "ARB", "Dual RAAS blockade - hyperkalemia/renal risk"),
    ("Beta-Blocker", "Central Alpha-Agonist", "Rebound HTN risk if clonidine/methyldopa stopped"),
    ("ACEI/CCB Combo", "ARB", "Contains ACEi component - dual RAAS risk"),
    ("Vasopressor", "ACE Inhibitor", "Opposing BP effects - midodrine may be blunted / masks hypotension"),
    ("Vasopressor", "ARB", "Opposing BP effects - midodrine may be blunted / masks hypotension"),
    ("Vasopressor", "Beta-Blocker", "Opposing BP effects - midodrine may be blunted / masks hypotension"),
    ("Vasopressor", "Calcium Channel Blocker", "Opposing BP effects - midodrine may be blunted / masks hypotension"),
    ("Vasopressor", "Central Alpha-Agonist", "Opposing BP effects - midodrine may be blunted / masks hypotension"),
    ("Vasopressor", "Vasodilator", "Opposing BP effects - midodrine may be blunted / masks hypotension"),
    ("Nitrate", "Beta-Blocker", "Additive hypotension"),
    ("Nitrate", "Calcium Channel Blocker", "Additive hypotension"),
    ("Nitrate", "Vasodilator", "Additive hypotension"),
    ("Thiazide-like Diuretic", "Loop Diuretic", "Sequential nephron blockade - risk of profound diuresis/electrolyte derangement"),
    ("Potassium Supplement", "ACE Inhibitor", "Hyperkalemia risk - also applies vs ARB"),
]


def _n(v):
    """A number, or None - matches how the Excel formulas treat a blank cell ("")."""
    if v is None or v == "":
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _r(v, d=1):
    return None if v is None else round(v, d)


def is_hdf_mod(mod):
    """Treatment_log_clinic AO: =IF(OR(E="HDF",E="HDF-OL"),"Yes","No")."""
    m = str(mod or "").strip().upper().replace(" ", "-")
    return m in ("HDF", "HDF-OL")


def anti_htn_class(med_name):
    """AntiHTN_Keywords lookup. Returns the drug class, or None. 'CREAM' -> topical, never classed."""
    t = str(med_name or "").upper()
    if not t or "CREAM" in t:
        return None
    for kw, cls in ANTIHTN_KEYWORDS:
        if kw in t:
            return cls
    return None


def _family(cls):
    """The broad class family a DDI pair is keyed on (text before the first '(')."""
    return cls.split("(")[0].strip() if cls else ""


def metrics(s):
    """Per-session derived metrics - the Treatment_log_clinic helper columns (AD:AP, plus the BP AF:AH).

    `s` is one EMR session dict. Returns a dict the per-patient panels render and the clinic rollups count.
    Keys mirror the workbook column meanings exactly.
    """
    uf = _n(s.get("uf"))                 # UF vol, mL (col R)
    sub = _n(s.get("sub_vol"))           # Sub. Vol, L (col S)
    tmin = _n(s.get("time"))             # Actual_time_(min) (col H)
    dry = _n(s.get("dry_wt"))            # Dry_Wt (col P)
    postw = _n(s.get("post_wt"))         # Post_Wt (col O)
    gain = _n(s.get("gain"))             # Gain % (Pre vs Dry Wt) (col Q)
    ektv = _n(s.get("ektv"))             # eKt/V (col X)
    psys, pdia = _n(s.get("pre_sys")), _n(s.get("pre_dia"))    # I, J
    qsys, qdia = _n(s.get("post_sys")), _n(s.get("post_dia"))  # K, L

    hdf = is_hdf_mod(s.get("mod"))
    uf_L = None if uf is None else uf / 1000.0                 # AG: =R/1000
    hours = None if tmin is None else tmin / 60.0              # AF: =H/60
    tcv = None if (uf_L is None or sub is None) else uf_L + sub  # AH: =AG+S  (Total Convective Volume, L)
    conv_per_kg = None if (tcv is None or not dry) else tcv / dry  # AI: =AH/P
    # AJ: UF Rate (mL/kg/hr) = R / P / AF
    uf_rate = None if (uf is None or not dry or not hours) else uf / dry / hours
    post_dry = None if (postw is None or dry is None) else postw - dry  # AK: =O-P

    uf_rate_flag = None if uf_rate is None else ("High (>13 mL/kg/hr)" if uf_rate > 13 else "OK")  # AL
    wt_pass = None if post_dry is None else ("Pass" if abs(post_dry) <= 1 else "Fail")             # AM
    fluid_pass = (None if (uf_rate_flag is None or wt_pass is None)                                # AN
                  else ("Pass" if (uf_rate_flag == "OK" and wt_pass == "Pass") else "Fail"))
    # AP: convective-volume tier (HDF sessions only)
    if not hdf:
        tier = "N/A (not HDF)"
    elif tcv is None:
        tier = None
    elif tcv >= 27:
        tier = "Premium (>=27L)"
    elif tcv >= 25:
        tier = "Target met (25-27L)"
    elif tcv >= 23:
        tier = "Near target (23-25L)"
    else:
        tier = "Below target (<23L)"
    idwg_flag = ("High (>4%)" if (gain is not None and gain > 4) else ("OK" if gain is not None else "-"))  # AQ
    if ektv is None or ektv == 0:                                                                   # AR
        ektv_flag = "Not measured this session"
    elif ektv >= 1.2:
        ektv_flag = "Adequate (>=1.2)"
    else:
        ektv_flag = "Low (<1.2)"

    # BP workbook: MAP recomputed from BP, never taken from the extract's MAP_post column.
    map_pre = None if (psys is None or pdia is None) else round((psys + 2 * pdia) / 3, 1)   # AF: =(I+2J)/3
    map_post = None if (qsys is None or qdia is None) else round((qsys + 2 * qdia) / 3, 1)  # AG: =(K+2L)/3
    if map_pre is None or map_post is None:                                                 # AH
        map_flag = None
    elif map_pre > 105 and map_post > 105:
        map_flag = "Pre & Post High"
    elif map_pre > 105:
        map_flag = "Pre High"
    elif map_post > 105:
        map_flag = "Post High"
    else:
        map_flag = "OK"

    return {
        "hdf": hdf, "uf_L": _r(uf_L), "sub": _r(sub), "tcv": _r(tcv),
        "conv_per_kg": _r(conv_per_kg, 2), "hours": _r(hours), "uf_rate": _r(uf_rate),
        "uf_rate_flag": uf_rate_flag, "post_dry": _r(post_dry), "wt_pass": wt_pass,
        "fluid_pass": fluid_pass, "tier": tier, "idwg": _r(gain), "idwg_flag": idwg_flag,
        "ektv": _r(ektv, 2), "ektv_flag": ektv_flag,
        "map_pre": map_pre, "map_post": map_post, "map_flag": map_flag,
        # unrounded copies: the workbook bands / averages on full precision (24.96 L is 23-25, not 25-27)
        "x": {"tcv": tcv, "uf_rate": uf_rate, "idwg": gain, "hours": hours, "sub": sub, "uf_L": uf_L},
    }


def session_driver(m, has_anti_htn):
    """Treatment_log_clinic AI (BP workbook): one 'driver' category per flagged session.

    From the ReadMe: Fluid/Volume (IDWG>=4% or post-weight still above dry weight), No AntiHTN Rx
    (high Pre-MAP with nothing on file), Non-Adherence/Underdose (high Pre-MAP despite meds and normal
    fluid gain), or Med Timing/UF Adequacy (everything else, mostly high Post-MAP).
    """
    flag = m.get("map_flag")
    if not flag or flag == "OK":
        return "-"
    pre_high = flag in ("Pre High", "Pre & Post High")
    post_high = flag in ("Post High", "Pre & Post High")
    idwg, post_dry = m.get("idwg"), m.get("post_dry")
    if (pre_high and idwg is not None and idwg >= 4) or (post_high and post_dry is not None and post_dry > 0.5):
        return "Fluid/Volume"
    if pre_high and not has_anti_htn:
        return "No AntiHTN Rx"
    if pre_high:
        return "Non-Adherence/Underdose"
    return "Med Timing/UF Adequacy"


# ---- per-patient rollups -------------------------------------------------------------------------

def _pct(n, d):
    return None if not d else round(100.0 * n / d, 0)


def patient_hdf(sessions):
    """HDF_Per_Patient row for one patient (cols B:T), computed over that patient's sessions.

    `sessions` already carry a .m = metrics(s). Only HDF-modality sessions count toward convective
    volume / tiers (ReadMe: a mixed-modality patient's HD sessions are excluded from HDF metrics).
    """
    total = len(sessions)                                             # B: all modalities
    hdf = [s for s in sessions if s["m"]["hdf"]]                      # C: HDF sessions
    X = lambda s, k: (s["m"].get("x") or {}).get(k, s["m"].get(k))   # full-precision value
    tcv = [X(s, "tcv") for s in hdf if X(s, "tcv") is not None]
    nh = len(hdf)
    below = sum(1 for v in tcv if v < 23)                            # J / I%
    near = sum(1 for v in tcv if 23 <= v < 25)                       # K
    mid = sum(1 for v in tcv if 25 <= v < 27)                        # L
    prem = sum(1 for v in tcv if v >= 27)                            # M
    atleast23 = sum(1 for v in tcv if v >= 23)                       # G%
    uf_rates = [X(s, "uf_rate") for s in sessions if X(s, "uf_rate") is not None]
    idwgs = [X(s, "idwg") for s in sessions if X(s, "idwg") is not None]
    ektvs = [s["m"]["ektv"] for s in sessions if s["m"]["ektv"]]
    hrs = [X(s, "hours") for s in hdf if X(s, "hours") is not None]
    subs = [X(s, "sub") for s in hdf if X(s, "sub") is not None]
    ufv = [X(s, "uf_L") for s in hdf if X(s, "uf_L") is not None]
    high_uf = sum(1 for s in sessions if s["m"]["uf_rate_flag"] == "High (>13 mL/kg/hr)")  # N
    under240 = sum(1 for s in hdf if _n(s.get("time")) is not None and _n(s.get("time")) < 240)  # O
    avg = lambda xs: round(sum(xs) / len(xs), 1) if xs else None
    pct_below = _pct(below, nh)
    # U: Probable Cause - Volume Below target (same order of tests as the workbook; R/S unrounded)
    r_hrs = sum(hrs) / len(hrs) if hrs else None
    s_sub = sum(subs) / len(subs) if subs else None
    if not nh:
        cause = ""
    elif below == 0:
        cause = "None — meeting target"
    elif r_hrs is not None and r_hrs < 3.9:
        cause = f"Shortened session time (avg {r_hrs:.1f} hrs, {under240} of {nh} sessions under 240 min)"
    elif s_sub is not None and s_sub < 18:
        cause = f"Low substitution volume (avg {s_sub:.1f}L) — check blood flow rate/access"
    elif high_uf / nh > 0.3:
        cause = "Frequent high UF rate limiting available substitution capacity"
    else:
        cause = "Mixed/unclear — review sessions individually"
    return {
        "total": total, "hdf": nh,
        "avg_tcv": avg(tcv), "min_tcv": round(min(tcv), 2) if tcv else None, "max_tcv": round(max(tcv), 2) if tcv else None,
        "pct_target": _pct(atleast23, nh), "pct_premium": _pct(prem, nh), "pct_below": pct_below,
        "below": below, "near": near, "mid": mid, "prem": prem,
        "high_uf": high_uf, "avg_uf_rate": avg(uf_rates), "avg_idwg": avg(idwgs),
        "avg_ektv": round(sum(ektvs) / len(ektvs), 2) if ektvs else None,
        "avg_hours": avg(hrs), "avg_sub": avg(subs), "avg_uf_vol": avg(ufv),
        "under240": under240, "cause": cause,
        # HDF_Per_Patient red flag: >=30% of a patient's HDF sessions below the 23L target
        "worklist": pct_below is not None and pct_below >= 30,
    }


def patient_hdf_months(sessions):
    """The HDF_Per_Patient row for each month the patient dialysed (the workbook is a monthly report),
    newest month first."""
    by = {}
    for s in sessions:
        m = str(s.get("date") or "")[:7]
        if len(m) == 7:
            by.setdefault(m, []).append(s)
    return [{"month": m, **patient_hdf(by[m])} for m in sorted(by, reverse=True)]


def patient_fluid(sessions):
    """Fluid_Balance row (cols B:I) - UF-rate and post-dry-weight pass rates per patient."""
    total = len(sessions)
    uf_ok = sum(1 for s in sessions if s["m"]["uf_rate_flag"] == "OK")
    wt_ok = sum(1 for s in sessions if s["m"]["wt_pass"] == "Pass")
    both = sum(1 for s in sessions if s["m"]["fluid_pass"] == "Pass")
    # cols G:I - which part failed (sessions with both flags known)
    f = lambda uf, wt: sum(1 for s in sessions if s["m"]["uf_rate_flag"] and s["m"]["wt_pass"]
                           and (s["m"]["uf_rate_flag"] != "OK") == uf and (s["m"]["wt_pass"] != "Pass") == wt)
    return {"total": total, "uf_ok": uf_ok, "wt_ok": wt_ok, "both": both, "pct_both": _pct(both, total),
            "fail_uf": f(True, False), "fail_wt": f(False, True), "fail_both": f(True, True)}


def patient_bp(sessions, med_names):
    """Patient_BP_Report + the driver tally. `med_names` = this patient's home-med names (for AntiHTN/DDI).

    Each session gets a driver (session_driver). Anti-HTN meds are classed from med_names; DDI pairs
    are surfaced from the set of classes present.
    """
    classes, meds = {}, []
    for nm in med_names:
        cls = anti_htn_class(nm)
        if cls:
            meds.append({"name": nm, "class": cls})
            classes[_family(cls)] = cls
    has_anti = bool(meds)
    fams = set(classes)
    ddi = [{"a": classes.get(_family(a), a), "b": classes.get(_family(b), b), "note": note}
           for a, b, note in DDI_PAIRS if _family(a) in fams and _family(b) in fams]
    rows, flagged, pre_hi, post_hi, maps = [], 0, 0, 0, []
    for s in sessions:
        m = s["m"]
        drv = session_driver(m, has_anti)
        rows.append({"date": s.get("date"), "map_pre": m["map_pre"], "map_post": m["map_post"],
                     "flag": m["map_flag"], "idwg": m["idwg"], "driver": drv})
        if m["map_flag"] and m["map_flag"] != "OK":
            flagged += 1
        if m["map_flag"] in ("Pre High", "Pre & Post High"):
            pre_hi += 1
        if m["map_flag"] in ("Post High", "Pre & Post High"):
            post_hi += 1
        if m["map_post"] is not None:
            maps.append(m["map_post"])
    # the patient's overall driver = the category with the most flagged sessions (Room_Schedule logic)
    tally = {}
    for r in rows:
        if r["driver"] != "-":
            tally[r["driver"]] = tally.get(r["driver"], 0) + 1
    driver = max(tally, key=tally.get) if tally else None
    return {"meds": meds, "ddi": ddi, "sessions": rows, "flagged": flagged, "pre_high": pre_hi,
            "post_high": post_hi, "avg_map_post": round(sum(maps) / len(maps), 1) if maps else None,
            "driver": driver, "driver_tally": tally}


# ---- clinic-wide rollups (gated; owner only) -----------------------------------------------------

def modality_mismatch(name, db_mod, sessions, pid=None):
    """Modality_Mismatch row: the DB-registered modality (Swidi_DB 'HDF' col) vs what the log shows.

    db_mod is the census `mod` (emr_core.patient_list copies Swidi_DB 'HDF'). Returns a mismatch dict
    or None when they agree / the DB modality is unknown.
    Mirrors Modality_Mismatch cols F (predominant) and G (match?).
    """
    hdf_n = sum(1 for s in sessions if s["m"]["hdf"])
    hd_n = len(sessions) - hdf_n
    predominant = "HDF" if hdf_n > hd_n else ("HD" if hd_n > hdf_n else "Tied")
    db = str(db_mod or "").strip().upper()
    db_is_hdf = db in ("HDF", "HDF-OL", "YES", "Y", "1", "TRUE")
    db_is_hd = db in ("HD", "NO", "N", "0", "FALSE")
    if not (db_is_hdf or db_is_hd):
        return None  # "DB modality unknown" - not a mismatch to action
    if db_is_hdf and hdf_n == 0:
        return {"pid": pid, "patient": name, "db": "HDF", "predominant": predominant, "hdf": hdf_n, "hd": hd_n,
                "detail": f"DB says HDF, but log shows {hd_n} HD session(s) and 0 HDF"}
    if db_is_hd and hdf_n > 0:
        return {"pid": pid, "patient": name, "db": "HD", "predominant": predominant, "hdf": hdf_n, "hd": hd_n,
                "detail": f"DB says HD, but log shows {hdf_n} HDF/HDF-OL session(s) out of {hdf_n + hd_n}"}
    return None


def clinic_months(patients):
    """Months (YYYY-MM) that have at least one session, newest first."""
    return sorted({str(s.get("date") or "")[:7] for p in patients for s in p["sessions"] if s.get("date")}, reverse=True)


def for_month(patients, month):
    """The same patients with only that month's sessions; patients with none that month drop out."""
    out = []
    for p in patients:
        ss = [s for s in p["sessions"] if str(s.get("date") or "").startswith(month)]
        if ss:
            out.append({**p, "sessions": ss})
    return out


def clinic_hdf(patients):
    """House-wide HDF quality. `patients` = [{pid, name, db_mod, sessions(with .m)}].

    Returns the HDF_Dashboard summary + the HDF_Per_Patient / Fluid_Balance tables + Modality_Mismatch.
    """
    rows, fluid, mismatch = [], [], []
    tier_tot = {"below": 0, "near": 0, "mid": 0, "prem": 0}
    hdf_pt = 0
    for p in patients:
        ss = p["sessions"]
        ph = patient_hdf(ss)
        ph.update(pid=p["pid"], name=p["name"])
        rows.append(ph)
        pf = patient_fluid(ss)
        pf.update(pid=p["pid"], name=p["name"])
        fluid.append(pf)
        if ph["hdf"] > 0:
            hdf_pt += 1
            for k in tier_tot:
                tier_tot[k] += ph[k]
        mm = modality_mismatch(p["name"], p.get("db_mod"), ss, p["pid"])
        if mm:
            mismatch.append(mm)
    hdf_sess = sum(tier_tot.values())
    dash = {"patients": len(patients), "hdf_patients": hdf_pt, "hdf_sessions": hdf_sess,
            "tiers": tier_tot,
            "tier_pct": {k: _pct(v, hdf_sess) for k, v in tier_tot.items()},
            "worklist": sum(1 for r in rows if r["worklist"])}
    rows.sort(key=lambda r: (r["pct_below"] is None, -(r["pct_below"] or 0)))
    return {"dashboard": dash, "per_patient": rows, "fluid": fluid, "mismatch": mismatch}


def clinic_bp(patients):
    """House-wide BP/MAP. Returns the High_PostMAP_Review worklist + a per-patient MAP/driver summary."""
    worklist, summary = [], []
    for p in patients:
        bp = patient_bp(p["sessions"], p.get("med_names", []))
        summary.append({"pid": p["pid"], "name": p["name"], "flagged": bp["flagged"],
                        "pre_high": bp["pre_high"], "post_high": bp["post_high"],
                        "avg_map_post": bp["avg_map_post"], "driver": bp["driver"],
                        "meds": bp["meds"], "ddi": bp["ddi"],  # [{name, class}] from the current home-med list
                        # every session's post- and pre-MAP, for the per-session pivot (one row per patient)
                        "sess": [[r["date"], r["map_post"], r["map_pre"]] for r in bp["sessions"]]})
        for r in bp["sessions"]:
            if r["map_post"] is not None and r["map_post"] > 105:  # High_PostMAP_Review: Post-MAP > 105
                worklist.append({"pid": p["pid"], "name": p["name"], **r})
    worklist.sort(key=lambda r: (r.get("date") or ""), reverse=True)
    summary.sort(key=lambda r: -r["flagged"])
    return {"worklist": worklist, "summary": summary,
            "totals": {"patients": len(patients), "flagged_sessions": len(worklist)}}
