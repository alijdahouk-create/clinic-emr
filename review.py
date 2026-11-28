"""Data review: finds duplicate / conflicting / impossible data in a patient's chart, and keeps the fixes.

A fix ('override') is stored by WHAT it is about (patient + date + test + value, field name, medicine name,
file path) - never by file id - so it keeps applying after rescans, and to every copy of the same value.
Actions:  hide   - the entry is wrong / a duplicate: not shown, not counted in Quality
          set    - the correct value (labs, session fields) or the correct fact (history fields)
          dismiss- 'this is not a problem': the issue is not raised again
Every fix records who (Windows user) and when, and can be undone (it is switched off, never deleted).
"""
import datetime as dt, getpass, json, os, re

PLAUSIBLE = {  # outside these limits a lab value is almost certainly a typing / unit error
    "Hemoglobin": (3, 20), "Potassium": (1.5, 9), "Phosphorus": (0.3, 16), "Calcium": (3, 16),
    "Calcium (Corrected)": (3, 16), "Albumin": (1, 6.5), "Ferritin": (1, 20000), "Transferrin Saturation": (1, 100),
    "PTH": (1, 5000), "Kt/V": (0.3, 4.5), "URR": (20, 95), "CaxP": (5, 150),
}


def ensure(con):
    con.execute("""CREATE TABLE IF NOT EXISTS overrides(id INTEGER PRIMARY KEY, pid TEXT, kind TEXT, key TEXT,
                   action TEXT, value TEXT, note TEXT, user TEXT, ts TEXT, active INT DEFAULT 1)""")
    con.execute("CREATE INDEX IF NOT EXISTS ix_ovr_pid ON overrides(pid, active)")


def vkey(v):
    """Lab value as a stable text key (11.8 and 11.80 are the same)."""
    try:
        return f"{float(v):g}"
    except (TypeError, ValueError):
        return str(v)


def lab_key(l):
    return f"{l['date']}|{l['test']}|{vkey(l.get('v'))}"


def session_key(s):
    return f"{s['date']}|{s.get('start') or ''}"


def load(con, pid=None):
    ensure(con)
    q = "SELECT id, pid, kind, key, action, value, note, user, ts FROM overrides WHERE active=1"
    rows = con.execute(q + (" AND pid=?" if pid else "") + " ORDER BY id", (pid,) if pid else ()).fetchall()
    return [dict(zip(("id", "pid", "kind", "key", "action", "value", "note", "user", "ts"), r)) for r in rows]


def add(con, pid, kind, key, action, value=None, note=None):
    ensure(con)
    # a newer fix for the same thing replaces the older one
    con.execute("UPDATE overrides SET active=0 WHERE pid=? AND kind=? AND key=? AND active=1", (pid, kind, key))
    cur = con.execute("INSERT INTO overrides(pid, kind, key, action, value, note, user, ts) VALUES(?,?,?,?,?,?,?,?)",
                      (pid, kind, key, action, None if value is None else json.dumps(value, ensure_ascii=False),
                       note, getpass.getuser(), dt.datetime.now().strftime("%Y-%m-%d %H:%M")))
    con.commit()
    return cur.lastrowid


def undo(con, oid):
    ensure(con)
    con.execute("UPDATE overrides SET active=0 WHERE id=?", (oid,))
    con.commit()


# ---- monthly flow-sheet review: who ticked a patient's month as reviewed, and when
def _ensure_flow(con):
    con.execute("""CREATE TABLE IF NOT EXISTS flow_reviewed(pid TEXT, month TEXT, user TEXT, ts TEXT,
                   PRIMARY KEY(pid, month))""")


def flow_reviewed(con, pid=None, month=None):
    """{pid: {month: {user, ts}}} for one patient and/or one month."""
    _ensure_flow(con)
    q, args = "SELECT pid, month, user, ts FROM flow_reviewed WHERE 1=1", []
    if pid:
        q, args = q + " AND pid=?", args + [pid]
    if month:
        q, args = q + " AND month=?", args + [month]
    out = {}
    for p, m, u, ts in con.execute(q, args):
        out.setdefault(p, {})[m] = {"user": u, "ts": ts}
    return out


def set_flow_reviewed(con, pid, month, done=True):
    _ensure_flow(con)
    if done:
        con.execute("INSERT OR REPLACE INTO flow_reviewed VALUES(?,?,?,?)",
                    (pid, month, getpass.getuser(), dt.datetime.now().strftime("%Y-%m-%d %H:%M")))
    else:
        con.execute("DELETE FROM flow_reviewed WHERE pid=? AND month=?", (pid, month))
    con.commit()


def apply(c, ovs):
    """Apply a patient's fixes to the chart dict (in place)."""
    by = {}
    for o in ovs:
        by.setdefault(o["kind"], {})[o["key"]] = o
    val = lambda o: json.loads(o["value"]) if o.get("value") else None
    L = by.get("lab", {})
    labs = []
    for l in c["labs"]:
        l["key"] = lab_key(l)  # the window sends this key back when the value is fixed
        o = L.get(l["key"])
        if o and o["action"] == "hide":
            continue
        if o and o["action"] == "set":
            l = {**l, "orig": l.get("v"), "v": val(o), "t": str(val(o)), "corrected": o.get("note") or True}
        labs.append(l)
    c["labs"] = labs
    S = by.get("session", {})
    sessions = []
    for s in c["sessions"]:
        o = S.get(session_key(s))
        if o and o["action"] == "hide":
            continue
        if o and o["action"] == "set":
            s = {**s, **(val(o) or {}), "corrected": o.get("note") or True}
        sessions.append(s)
    c["sessions"] = sessions
    for key, o in by.get("profile", {}).items():
        if o["action"] == "set":
            c["profile"][key] = {"v": val(o), "file": "corrected in Data review", "asof": o["ts"][:10], "corrected": True}
    for kind in ("home_meds", "hd_meds"):
        hid = {k.split("|", 1)[1] for k, o in by.get("med", {}).items() if o["action"] == "hide" and k.startswith(kind + "|")}
        if hid:
            c[kind]["items"] = [m for m in c[kind]["items"] if m["med"] not in hid]
            for h in c[kind].get("history", []):
                for v in h.get("versions", []):
                    if v["med"] in hid:
                        v["current"] = False
                        v["hidden"] = True
                h["active"] = any(v.get("current") for v in h.get("versions", []))
    hd = {k for k, o in by.get("doc", {}).items() if o["action"] == "hide"}
    if hd:
        c["docs"] = [d for d in c["docs"] if d["path"].lower() not in hd]
    c["overrides"] = ovs


def issues(c, ovs, generic=None):
    """Problems worth a look, each with the choices offered to fix it. generic(med name) -> ingredient."""
    dismissed = {o["key"] for o in ovs if o["kind"] == "issue" and o["action"] == "dismiss"}
    out = []

    def add_issue(iid, area, title, detail, options):
        if iid not in dismissed:
            out.append({"id": iid, "area": area, "title": title, "detail": detail, "options": options})

    # labs: the same test on the same day with different values
    days = {}
    for l in c["labs"]:
        if l.get("v") is not None:
            days.setdefault((l["date"], l["test"]), []).append(l)
    for (d, t), ls in sorted(days.items(), reverse=True):
        vals = {vkey(l["v"]) for l in ls}
        if len(vals) > 1 and t not in ("Kt/V", "URR"):  # treatment-log eKt/V and lab Kt/V differ by method
            add_issue(f"labclash|{d}|{t}", "Labs", f"{t} on {d}: {len(vals)} different results",
                      "The same test on the same day has different values in different files. Keep the correct one.",
                      [{"label": f"{vkey(l['v'])}  ({'repeat' if l.get('src') == 'repeat' else 'N7' if l.get('rank', 0) == 0 else 'other'} · {l['file']})",
                        "keep": l["key"], "hide": [x["key"] for x in ls if x is not l]} for l in ls])
    # labs: impossible values
    for l in c["labs"]:
        lim = PLAUSIBLE.get(l["test"])
        if lim and l.get("v") is not None and not (lim[0] <= l["v"] <= lim[1]):
            add_issue(f"labrange|{lab_key(l)}", "Labs", f"{l['test']} {vkey(l['v'])} on {l['date']} is outside possible values",
                      f"Possible range {lim[0]}–{lim[1]}. Probably a typing or unit error in {l['file']}.",
                      [{"label": "Hide this value", "hide": [l["key"]]}, {"label": "Correct the value…", "correct_lab": l["key"], "v": l["v"]}])
    # sessions: several on one day, impossible numbers
    by_day = {}
    for s in c["sessions"]:
        by_day.setdefault(s["date"], []).append(s)
    for d, ss in sorted(by_day.items(), reverse=True):
        if len(ss) > 1:
            add_issue(f"sessdup|{d}", "Dialysis sessions", f"{len(ss)} sessions on {d}",
                      "Usually the same session copied with a slightly different start time. Keep the correct one (or keep all if it was a real extra session).",
                      [{"label": f"Start {s.get('start') or '–'} · pre {s.get('pre_wt')} / post {s.get('post_wt')} kg · {s['file']}",
                        "keep_session": session_key(s), "hide_sessions": [session_key(x) for x in ss if x is not s]} for s in ss])
    for s in c["sessions"]:
        bad = []
        pw, qw, dw = s.get("pre_wt"), s.get("post_wt"), s.get("dry_wt")
        if pw is not None and not 20 <= pw <= 250:
            bad.append(f"pre weight {pw}")
        if pw and qw and qw > pw + 1:
            bad.append(f"post weight {qw} is higher than pre weight {pw}")
        if pw and dw and abs(pw - dw) > 10:
            bad.append(f"pre weight {pw} is {abs(pw - dw):.0f} kg from dry weight {dw}")
        for k in ("pre_sys", "post_sys"):
            if s.get(k) is not None and not 50 <= s[k] <= 260:
                bad.append(f"{k.replace('_', ' ')} {s[k]}")
        if bad:
            add_issue(f"sessval|{session_key(s)}", "Dialysis sessions", f"Session {s['date']}: " + "; ".join(bad),
                      f"From {s['file']}.", [{"label": "Hide this session", "hide_sessions": [session_key(s)]},
                                             {"label": "Correct the numbers…", "correct_session": session_key(s), "s": {
                                                 k: s.get(k) for k in ("pre_wt", "post_wt", "dry_wt", "pre_sys", "pre_dia", "post_sys", "post_dia")}}])
    # history: one fact, different answers in different extracts
    for field, vals in c.get("profile_all", {}).items():
        if field in c["profile"] and c["profile"][field].get("corrected"):
            continue
        distinct = {}
        for v in vals:
            k = same_meaning(field, v["v"])
            if k:
                d = distinct.setdefault(k, {"v": v["v"], "n": 0, "last": "", "file": v["file"]})
                d["n"] += 1
                if v["asof"] >= d["last"]:
                    d["last"], d["file"] = v["asof"], v["file"]
        if len(distinct) > 1:
            add_issue(f"profile|{field}", "History", f"{field}: {len(distinct)} different values in the extracts",
                      "Pick the correct one – it is used from now on, whatever the extracts say.",
                      [{"label": f"{d['v']}  ({d['n']} extract{'s' if d['n'] > 1 else ''}, latest {d['last']} · {d['file']})",
                        "set_profile": field, "value": d["v"]} for d in sorted(distinct.values(), key=lambda d: -d["n"])])
    # medicines: the same drug twice on the current list
    for kind, label in (("home_meds", "Home medications"), ("hd_meds", "Dialysis medications")):
        groups = {}
        for m in c[kind]["items"]:
            g = (generic(m["med"]) if generic else m["med"]).lower()
            groups.setdefault(g, []).append(m)
        for g, ms in groups.items():
            if len(ms) > 1 and not re.search(r"heparin|vaccin", g):
                add_issue(f"meddup|{kind}|{g}", label, f"{g} is listed {len(ms)} times",
                          "Probably the same medicine entered twice (brand and generic, or an old dose not stopped). Keep the right entry.",
                          [{"label": f"{m['med']}  {m.get('dose') or m.get('comments') or m.get('sched') or ''}",
                            "hide_meds": [f"{kind}|{x['med']}" for x in ms if x is not m]} for m in ms])
    return out


def same_meaning(field, v):
    """Writing differences that mean the same thing ('m' / 'male', '2024-10-01' / 45566 / '10/01/2024',
    'A' / 'A (Rh positive)') are not conflicts."""
    s = str(v).strip().lower()
    if field == "Gender":
        return s[:1]
    if field in ("Date of birth", "Started HD", "Present since"):
        import emr_core
        return emr_core.to_date(v if not re.fullmatch(r"\d{5}", s) else int(s)) or s
    if field == "Blood group":
        return re.sub(r"[^abo0]", "", s.split("(")[0]).replace("0", "o")
    return re.sub(r"\W", "", s)
