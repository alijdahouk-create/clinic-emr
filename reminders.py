"""WeCare update reminders (owner, 2026-12-05): every exclusion that is ACTIVE in the newest N7 'Active exclusions
log' needs its WeCare documentation, renewed on its own schedule. Rules below in RULES (one place to edit):

  N7 exclusion (active)                    WeCare request that documents it                      renew
  DVEXCLUSION_004 BMD non-compliance       MOH Referral 'Dvexclusion_004' (family meeting)        every 12 months
  DVEXCLUSION_003 parathyroidectomy planned MOH Referral 'Dvexclusion_003'                         every 12 months
  VAC054 patient refusal                   VAC exclusion 'VAC-EX 054 Patient Refusal'             yearly, in January
                                                                                                  (or December before)
  VAC053 access failure / surgically unfit VAC exclusion 'VAC-EX053 surgically Unfit'             every 12 months
  VAC055 medically unfit                   VAC exclusion 'VAC-EX 055 Medically Unfit'             every 12 months
                                           + cardiac echo (patient folder or WeCare VS067)        every 6 months
Cancelled / disapproved WeCare requests never count.
"""
import datetime as dt
import json
import re

import emr_core as E
import scorecard as SC

# renewals are by MONTH (owner, 2026-12-05): due in the month one year (echo: 6 months) after the WeCare request /
# echo - 'due now' during that month, 'due soon' the month before, 'overdue' once the month has passed
RULES = [
    {"key": "bmd_nc", "n7": r"exclusion_?0*4(?!\d)", "label": "BMD non-compliance (DVEXCLUSION_004)",
     "what": "Family meeting – WeCare non-compliance request (MOH Referral, Dvexclusion_004)",
     "wecare": ("MOH Referral", r"dvexclusion_?0*4(?!\d)|non.?compli"), "months": 12},
    {"key": "ptx_planned", "n7": r"exclusion_?0*3(?!\d)", "label": "Parathyroidectomy planned (DVEXCLUSION_003)",
     "what": "Renew the planned parathyroidectomy on WeCare (MOH Referral, Dvexclusion_003)",
     "wecare": ("MOH Referral", r"dvexclusion_?0*3(?!\d)"), "months": 12},
    {"key": "vac_refusal", "n7": r"vac\s*-?\s*(ex)?\s*0*54", "label": "VAC patient refusal (VAC054)",
     "what": "Renew the patient refusal on WeCare (VAC exclusion, 054) – once a year in January (or December before)",
     "wecare": ("VAC exclusion", r"0*54\b|refus"), "january": True},
    {"key": "vac_surgical", "n7": r"vac\s*-?\s*(ex)?\s*0*53", "label": "VAC access failure / surgically unfit (VAC053)",
     "what": "Renew surgically unfit / multiple access failure on WeCare (VAC exclusion, 053)",
     "wecare": ("VAC exclusion", r"0*53\b|surgical"), "months": 12},
    {"key": "vac_medical", "n7": r"vac\s*-?\s*(ex)?\s*0*55", "label": "VAC medically unfit (VAC055)",
     "what": "Renew medically unfit on WeCare (VAC exclusion, 055); echo every 6 months",
     "wecare": ("VAC exclusion", r"0*55\b|medically"), "months": 12, "echo_months": 6},
]
ECHO_DOC = re.compile(r"echo", re.I)
NOT_CARDIAC = re.compile(r"doppler|duplex|vac", re.I)  # vascular-access ultrasound reports are not the cardiac echo


def _d(s):
    try:
        return dt.date.fromisoformat(str(s)[:10])
    except ValueError:
        return None


def _due_month(d, months):
    """The month (first day) that is `months` after the month of d."""
    m = d.month - 1 + months
    return dt.date(d.year + m // 12, m % 12 + 1, 1)


def _state(due, today):
    """due = first day of the due month."""
    if due is None:
        return "missing"
    cur = dt.date(today.year, today.month, 1)
    if due < cur:
        return "overdue"
    if due == cur:
        return "due now"
    return "due soon" if due == _due_month(cur, 1) else "ok"


def _active_exclusions(con, today):
    """Rows of the newest full N7 exclusion log (uploaded or on the share) still valid today, + EMR-added ones."""
    try:
        logs = sorted(SC.uploaded_logs() + SC.share_logs(con), key=lambda l: (l["date"], l["uploaded"]))
    except Exception:
        logs = []
    log = logs[-1] if logs else None
    rows = []
    iso = today.isoformat()
    for e in (log["rows"] if log else []):
        u = str(e.get("until") or "")
        if (not u or u == "None" or u >= iso) and str(e.get("from") or "") <= iso:
            rows.append({**e, "src": "N7 log"})
    for e in SC.manual_list():
        u = str(e.get("until") or "")
        if (not u or u >= iso) and str(e.get("from") or "") <= iso and not SC._newer_log(log, e):
            rows.append({**e, "src": "added in EMR"})
    return rows, ({"file": log["file"], "date": log["date"]} if log else None)


def build(con, today=None):
    import wecare as W
    today = today or dt.date.today()
    excl, log = _active_exclusions(con, today)
    master = {}
    mfid, _ = E.master_file(con)
    if mfid:
        for p, d in con.execute("SELECT pid, data FROM records WHERE file_id=? AND kind='master'", (mfid,)):
            r = json.loads(d)
            master[p] = {"name": r.get("Name_(N7)") or p, "status": str(r.get("Status") or "").strip(),
                         "shift": r.get("Shift") or "", "doc": r.get("1ry_physician") or ""}
    wec = {}
    for r in W.all_rows(con):
        if re.search(r"cancel|disapprov", str(r.get("status") or ""), re.I):
            continue
        wec.setdefault(r["pid"], []).append(r)
    # cardiac echo: patient-folder documents named '...Echo...' and WeCare VS067 cardiac echo procedures
    echo = {}
    for p, path, dd in con.execute("SELECT d.pid, f.path, f.doc_date FROM docs d JOIN files f ON f.id=d.file_id "
                                   "WHERE lower(f.path) LIKE '%echo%'"):
        name = str(path).replace("\\", "/").rsplit("/", 1)[-1]
        if ECHO_DOC.search(name) and not NOT_CARDIAC.search(name) and _d(dd):
            echo.setdefault(p, []).append((_d(dd), "report " + name[:60]))
    for p, rs in wec.items():
        for r in rs:
            g = dict(r.get("vac") or [])
            if any("cardiac echo" in str(g.get(k) or "").lower() for k in
                   ("Approved primary procedure", "Approved secondary procedure", "Approved tertiary procedure",
                    "Post-surgery primary procedure", "Post-surgery secondary procedure")):
                when = _d(g.get("Real operation date")) or _d(r.get("created"))
                if when:
                    echo.setdefault(p, []).append((when, f"WeCare #{r['id']} cardiac echo"))
    out, seen = [], set()
    for e in excl:
        p = e.get("pid")
        m = master.get(p)
        if not m or not m["status"].lower().startswith("active"):
            continue  # reminders only for the clinic's active patients
        code = f"{e.get('code') or ''} {e.get('text') or ''}"
        for rule in RULES:
            if not re.search(rule["n7"], str(e.get("code") or ""), re.I) or (p, rule["key"]) in seen:
                continue
            seen.add((p, rule["key"]))
            typ, rx = rule["wecare"]
            docs = sorted((r for r in wec.get(p, []) if r.get("type") == typ and
                           re.search(rx, f"{r.get('reason') or ''} {r.get('exclusion') or ''} {r.get('subject') or ''}", re.I)),
                          key=lambda r: r.get("created") or "", reverse=True)
            last = _d(docs[0]["created"]) if docs else None
            if rule.get("january"):
                # one renewal per year, done in January or in the December before it
                cycle_start = dt.date(today.year, 12, 1) if today.month == 12 else dt.date(today.year - 1, 12, 1)
                done = last is not None and last >= cycle_start
                jan = dt.date(cycle_start.year + 1, 1, 1)  # due month: January (December before also counts)
                if done:
                    next_due, st = dt.date(cycle_start.year + 2, 1, 1), "ok"
                elif today.month in (12, 1):
                    next_due, st = jan, "due now"
                else:
                    next_due, st = jan, ("missing" if not docs else "overdue")
            else:
                next_due = _due_month(last, rule["months"]) if last else None
                st = _state(next_due, today)
            item = {"pid": p, "name": m["name"], "shift": m["shift"], "doc": m["doc"], "rule": rule["key"],
                    "label": rule["label"], "what": rule["what"], "n7_code": e.get("code"), "n7_text": e.get("text"),
                    "n7_from": e.get("from"), "n7_until": e.get("until"), "n7_src": e["src"],
                    "last": last.isoformat() if last else None, "next": next_due.isoformat()[:7] if next_due else None,
                    "status": st, "wecare_id": docs[0]["id"] if docs else None,
                    "wecare_status": docs[0].get("status") if docs else None, "wecare_count": len(docs)}
            if rule.get("echo_months"):
                ev = sorted(echo.get(p, []), reverse=True)
                le = ev[0][0] if ev else None
                nd = _due_month(le, rule["echo_months"]) if le else None
                item.update(echo_last=le.isoformat() if le else None, echo_src=ev[0][1] if ev else None,
                            echo_next=nd.isoformat()[:7] if nd else None, echo_status=_state(nd, today))
            out.append(item)
    rank = {"missing": 0, "overdue": 1, "due now": 2, "due soon": 3, "ok": 4}
    worst = lambda x: min(rank.get(x["status"], 5), rank.get(x.get("echo_status") or "ok", 5))
    out.sort(key=lambda x: (worst(x), x["label"], str(x["name"]).lower()))
    todo = [x for x in out if worst(x) < 4]
    return {"today": today.isoformat(), "log": log, "items": out, "todo": len(todo),
            "rules": [{k: r[k] for k in ("key", "label", "what")} for r in RULES]}
