"""Medication safety for Clinic EMR: generic names, drug-drug interactions, review reminders, prescriptions.

Online lookups send DRUG NAMES ONLY (never a patient name or ID):
  - RxNav (US National Library of Medicine): brand / misspelled name -> generic ingredient
  - openFDA drug labels: the 'Drug interactions', 'Contraindications' and boxed-warning sections
Answers are cached in the EMR database for 30 days, so a patient's check is instant after the first time
and still works when the internet is down.
"""
import datetime as dt, difflib, json, re, time, urllib.error, urllib.parse, urllib.request

CACHE_DAYS = 30
UA = {"User-Agent": "ClinicEMR/1.0"}

# brands used locally that the US databases do not know -> generic (extend freely)
BRANDS = {
    "aspicot": "aspirin", "betaserc": "betahistine", "astatin": "atorvastatin", "atorva": "atorvastatin", "atorvastatin": "atorvastatin", "heparinol1": "heparin",
    "pantozol": "pantoprazole", "gasec": "omeprazole", "nexium": "esomeprazole", "tabuvan": "valsartan",
    "diovan": "valsartan", "concor": "bisoprolol", "adalat": "nifedipine", "norvasc": "amlodipine",
    "carbocet": "calcium carbonate", "recormon": "epoetin beta", "eprex": "epoetin alfa", "aranesp": "darbepoetin alfa",
    "mircera": "methoxy polyethylene glycol-epoetin beta", "ferosac": "iron sucrose", "venofer": "iron sucrose",
    "ferinject": "ferric carboxymaltose", "monofer": "ferric derisomaltose", "one-alpha": "alfacalcidol",
    "one alpha": "alfacalcidol", "heparinol": "heparin", "glandy": "cinacalcet", "mimpara": "cinacalcet",
    "duraloc": "sodium citrate", "paracetol": "acetaminophen", "panadol": "acetaminophen", "paracetamol": "acetaminophen",
    "renvela": "sevelamer carbonate", "renagel": "sevelamer hydrochloride", "fosrenol": "lanthanum carbonate",
    "velphoro": "sucroferric oxyhydroxide", "calcium acetate": "calcium acetate", "rocaltrol": "calcitriol",
    "zemplar": "paricalcitol", "lipitor": "atorvastatin", "crestor": "rosuvastatin", "plavix": "clopidogrel",
    "aspocid": "aspirin", "jusprin": "aspirin", "eliquis": "apixaban", "xarelto": "rivaroxaban", "pradaxa": "dabigatran",
    "clexane": "enoxaparin", "marevan": "warfarin", "coumadin": "warfarin", "lasix": "furosemide", "aldactone": "spironolactone",
    "glucophage": "metformin", "januvia": "sitagliptin", "galvus": "vildagliptin", "trajenta": "linagliptin",
    "lantus": "insulin glargine", "novorapid": "insulin aspart", "mixtard": "insulin isophane", "tresiba": "insulin degludec",
    "amaryl": "glimepiride", "diamicron": "gliclazide", "lyrica": "pregabalin", "neurontin": "gabapentin",
    "zyloric": "allopurinol", "uloric": "febuxostat", "coversyl": "perindopril", "zestril": "lisinopril",
    "micardis": "telmisartan", "cozaar": "losartan", "atacand": "candesartan", "aprovel": "irbesartan",
    "exforge": "amlodipine / valsartan", "carvid": "carvedilol", "dilatrend": "carvedilol", "tenormin": "atenolol",
    "apresoline": "hydralazine", "catapres": "clonidine", "nitroderm": "nitroglycerin", "imdur": "isosorbide mononitrate",
    "eltroxin": "levothyroxine", "euthyrox": "levothyroxine", "augmentin": "amoxicillin / clavulanate",
    "ciprobay": "ciprofloxacin", "tavanic": "levofloxacin", "flagyl": "metronidazole", "zinnat": "cefuroxime",
    "rocephin": "ceftriaxone", "tazocin": "piperacillin / tazobactam", "meronem": "meropenem", "zyvox": "linezolid",
    "vancocin": "vancomycin", "septrin": "sulfamethoxazole / trimethoprim", "zithromax": "azithromycin",
    "klacid": "clarithromycin", "diflucan": "fluconazole", "nephro vitamins": "multivitamin", "nephrovit": "multivitamin",
    "vitamin d": "cholecalciferol", "d-max": "cholecalciferol", "devarol": "cholecalciferol", "brufen": "ibuprofen",
    "voltaren": "diclofenac", "tramal": "tramadol", "zantac": "ranitidine", "motilium": "domperidone",
    "plasil": "metoclopramide", "senokot": "senna", "duphalac": "lactulose", "ativan": "lorazepam", "xanax": "alprazolam",
    "cipralex": "escitalopram", "seroquel": "quetiapine", "haldol": "haloperidol", "sevelamer": "sevelamer carbonate",
}

# drug -> class words that FDA labels use, so 'avoid NSAIDs' matches ibuprofen etc.
CLASSES = [
    (r"ibuprofen|diclofenac|naproxen|celecoxib|meloxicam|ketorolac|indomethacin|aspirin", ["nsaid", "nonsteroidal anti-inflammatory"]),
    (r"warfarin|apixaban|rivaroxaban|dabigatran|edoxaban|enoxaparin|heparin", ["anticoagulant"]),
    (r"clopidogrel|ticagrelor|prasugrel|aspirin", ["antiplatelet", "platelet aggregation inhibitor"]),
    (r"lisinopril|perindopril|enalapril|ramipril|captopril", ["ace inhibitor", "angiotensin-converting enzyme"]),
    (r"valsartan|losartan|telmisartan|candesartan|irbesartan|olmesartan", ["angiotensin receptor blocker", "arb", "angiotensin ii receptor"]),
    (r"spironolactone|eplerenone|amiloride|triamterene", ["potassium-sparing diuretic", "potassium sparing"]),
    (r"amlodipine|nifedipine|diltiazem|verapamil|felodipine", ["calcium channel blocker"]),
    (r"bisoprolol|carvedilol|metoprolol|atenolol|propranolol|labetalol", ["beta-blocker", "beta blocker", "beta-adrenergic"]),
    (r"atorvastatin|rosuvastatin|simvastatin|pravastatin", ["statin", "hmg-coa reductase"]),
    (r"omeprazole|esomeprazole|pantoprazole|lansoprazole|rabeprazole", ["proton pump inhibitor"]),
    (r"insulin|glimepiride|gliclazide|glibenclamide|glipizide|sitagliptin|linagliptin|vildagliptin|metformin", ["antidiabetic", "insulin", "hypoglycemic"]),
    (r"escitalopram|sertraline|fluoxetine|paroxetine|citalopram", ["ssri", "selective serotonin reuptake"]),
    (r"tramadol|morphine|oxycodone|fentanyl|codeine", ["opioid"]),
    (r"lorazepam|alprazolam|diazepam|clonazepam|midazolam", ["benzodiazepine", "cns depressant"]),
    (r"ciprofloxacin|levofloxacin|moxifloxacin", ["fluoroquinolone", "quinolone"]),
    (r"clarithromycin|erythromycin|fluconazole|itraconazole|ketoconazole", ["cyp3a4 inhibitor", "strong cyp3a inhibitor"]),
    (r"calcium carbonate|calcium acetate|sevelamer|lanthanum|sucroferric", ["phosphate binder", "antacid"]),
    (r"iron sucrose|ferric|ferrous|iron", ["iron"]),
    (r"haloperidol|quetiapine|ondansetron|domperidone|azithromycin|clarithromycin|levofloxacin|ciprofloxacin|citalopram|escitalopram", ["qt prolongation", "qt interval"]),
]

ANTIBIOTICS = r"vancomycin|teicoplanin|cefazolin|ceftriaxone|cefuroxime|ceftazidime|cefepime|cephalexin|meropenem|imipenem|ertapenem|piperacillin|amoxicillin|ampicillin|augmentin|clavulan|ciprofloxacin|levofloxacin|moxifloxacin|gentamicin|amikacin|tobramycin|metronidazole|clindamycin|doxycycline|linezolid|azithromycin|clarithromycin|sulfamethoxazole|trimethoprim|nitrofurantoin|fluconazole|daptomycin|colistin|tigecycline|rifampicin"
ANTICOAG = r"warfarin|apixaban|rivaroxaban|dabigatran|edoxaban|enoxaparin|fondaparinux"
IV_IRON = r"iron sucrose|ferric carboxymaltose|ferric derisomaltose|iron dextran|ferumoxytol|ferosac|venofer|ferinject|monofer"
ESA = r"epoetin|darbepoetin|recormon|eprex|aranesp|mircera"
BINDERS = r"sevelamer|lanthanum|sucroferric|calcium carbonate|calcium acetate|renvela|renagel|fosrenol|velphoro|carbocet"


def _get(url, timeout=12):
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=timeout) as r:
        return json.loads(r.read())


def _db(con):
    con.executescript("""CREATE TABLE IF NOT EXISTS drug_names(raw TEXT PRIMARY KEY, generic TEXT, src TEXT, fetched REAL);
        CREATE TABLE IF NOT EXISTS drug_labels(generic TEXT PRIMARY KEY, data TEXT, fetched REAL);
        CREATE TABLE IF NOT EXISTS prescriptions(id INTEGER PRIMARY KEY, pid TEXT, created TEXT, data TEXT);""")


def _fresh(ts):
    return ts and time.time() - ts < CACHE_DAYS * 86400


def clean_name(raw):
    """'#Bisoprolol (CONCOR) 5 mg_Tablet_oral' -> ('bisoprolol', 'concor'); 'PANTOZOL 40MG TAB' -> ('pantozol', None)."""
    s = re.sub(r"^[#*\s]+", "", str(raw)).replace("_", " ")
    m = re.match(r"([A-Za-z][A-Za-z \-/,]+?)\s*\(([^)]+)\)", s)
    if m:
        return m.group(1).strip().lower(), m.group(2).strip().lower()
    words = re.split(r"\s+(?=\d)|\s+(?:tab|tabs|tablet|cap|caps|capsule|inj|injection|syrup|amp|vial|sachet|film|coated|gastro|pre-?filled|iu|mg|mcg)\b",
                     s, maxsplit=1, flags=re.I)[0]
    return re.sub(r"\s+", " ", words).strip().lower(), None


# given to (almost) every dialysis patient for the circuit / catheter / season: not checked pair by pair
NOT_CHECKED = r"^heparin$|citrate|multivitamin|vaccin|influvac|vaxigrip|\bsaline\b|sodium chloride|lidocaine|fusid"


def generic(con, raw, online=True):
    """Generic ingredient for one medication line (cached)."""
    _db(con)
    row = con.execute("SELECT generic, fetched, src FROM drug_names WHERE raw=?", (raw,)).fetchone()
    if row and (row[2] != "unknown" or _fresh(row[1])):
        return row[0]
    g, src = resolve(raw, online)
    if src != "offline":
        con.execute("INSERT OR REPLACE INTO drug_names VALUES(?,?,?,?)", (raw, g, src, time.time()))
        con.commit()
    return g


def resolve(raw, online=True):
    """(generic, source) without touching the database - safe to run in parallel threads."""
    name, brand = clean_name(raw)
    g, src = None, "unknown"
    for cand in (name, brand):
        if cand and cand in BRANDS:
            g, src = BRANDS[cand], "local"
            break
    if not g and name in BRANDS.values():
        g, src = name, "local"
    if not g and brand and re.search(r"[a-z]{4}", name):  # '#Generic (BRAND)' format: the first part is the generic
        g, src = name, "n7"
    if not g and online:
        try:
            j = _get("https://rxnav.nlm.nih.gov/REST/approximateTerm.json?maxEntries=1&term=" + urllib.parse.quote(name))
            cand = (j.get("approximateGroup", {}).get("candidate") or [{}])[0]
            if cand.get("rxcui") and float(cand.get("score") or 0) >= 6:
                rel = _get(f"https://rxnav.nlm.nih.gov/REST/rxcui/{cand['rxcui']}/related.json?tty=IN")
                ins = [c["name"] for grp in rel.get("relatedGroup", {}).get("conceptGroup", []) or []
                       for c in grp.get("conceptProperties", []) or []]
                # only accept a match that looks like what was typed (stops 'Astatin' becoming 'nystatin')
                ins = [i.lower() for i in ins]
                close = lambda i: difflib.SequenceMatcher(None, name.split()[0], i.split()[0]).ratio() >= 0.75 \
                    or name.split()[0][:5] == i[:5]
                if ins and any(close(i) for i in ins):
                    g, src = " / ".join(sorted(set(ins))), "rxnav"
        except Exception:
            src = "offline"
            STATUS["offline"] = True
    return g or name, src


def fetch_label(gen):
    """openFDA label sections for one generic, or None; raises when offline. No database use (thread-safe)."""
    first = gen.split(" / ")[0]
    try:
        q = urllib.parse.quote(f'openfda.generic_name:"{first}"+openfda.substance_name:"{first}"', safe=':+"')
        j = _get(f"https://api.fda.gov/drug/label.json?search={q}&limit=15")
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None
        raise
    res = j.get("results", [])
    # the single-ingredient label first (not a combination product that happens to contain the drug)
    exact = [r for r in res if [n.lower() for n in r.get("openfda", {}).get("generic_name", [])] == [first.lower()]]
    best = max(exact or res, key=lambda r: len(" ".join(r.get("drug_interactions", []))), default=None)
    if not best:
        return None
    return {k: " ".join(best.get(k, []))[:60000] for k in
            ("drug_interactions", "contraindications", "boxed_warning", "warnings_and_cautions", "warnings")}


def label(con, gen, online=True):
    """openFDA label sections for one generic (cached). None when unknown."""
    return labels_for(con, [gen], online).get(gen)


def labels_for(con, gens, online=True):
    """Labels for several generics: cached ones from the database, the rest fetched in parallel."""
    _db(con)
    out, todo, stale = {}, [], {}
    for g in gens:
        row = con.execute("SELECT data, fetched FROM drug_labels WHERE generic=?", (g,)).fetchone()
        if row and _fresh(row[1]):
            out[g] = json.loads(row[0]) if row[0] else None
        else:
            stale[g] = json.loads(row[0]) if row and row[0] else None
            todo.append(g)
    if todo and online:
        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(max_workers=6) as ex:
            res = dict(zip(todo, ex.map(lambda g: _try(fetch_label, g), todo)))
        for g, (ok, data) in res.items():
            if ok:
                out[g] = data
                con.execute("INSERT OR REPLACE INTO drug_labels VALUES(?,?,?)",
                            (g, json.dumps(data) if data else "", time.time()))
            else:
                out[g] = stale[g]  # offline: use what we had
        con.commit()
    for g in todo:
        out.setdefault(g, stale[g])
    return out


def _try(fn, *a):
    try:
        return True, fn(*a)
    except Exception:
        STATUS["offline"] = True
        return False, None


STATUS = {"offline": False}  # set when the last check could not reach the internet (cached answers were used)


TOGETHER = re.compile(r"concomitant|co-?administ|in combination|combined with|together with|taking|receiving|"
                      r"use of .{0,40} with|with (other )?(drugs|medications|agents)|interact", re.I)


def _terms(gen):
    words = [w.strip() for w in gen.split("/") if w.strip()]
    terms = set(words)
    for rx, cls in CLASSES:
        if re.search(rx, gen):
            terms.update(cls)
    return terms


def _sentences(text, term):
    out = []
    for s in re.split(r"(?<=[.;])\s+", text):
        if re.search(r"\b" + re.escape(term) + r"s?\b", s, re.I):
            out.append(s.strip()[:400])
    return out


def severity(text):
    t = text.lower()
    if re.search(r"contraindicat|do not (use|coadminister|administer)|avoid (concomitant|use|coadministration)|fatal|life-threatening", t):
        return "high"
    if re.search(r"bleeding|hyperkalemia|qt|serotonin syndrome|hypoglycemi|respiratory depression|toxicity|monitor", t):
        return "moderate"
    return "low"


def interactions(con, meds, online=True):
    """meds: list of medication strings. Returns (drugs, alerts). Each alert names both drugs, the label
    sentence that mentions the other drug (or its class) and a severity from the wording."""
    _db(con)
    STATUS["offline"] = False
    names = {}
    todo = []
    for m in meds:  # cached names first, the rest resolved in parallel
        row = con.execute("SELECT generic, fetched, src FROM drug_names WHERE raw=?", (m,)).fetchone()
        if row and (row[2] != "unknown" or _fresh(row[1])):
            names[m] = row[0]
        else:
            todo.append(m)
    if todo:
        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(max_workers=6) as ex:
            for m, (g, src) in zip(todo, ex.map(lambda m: resolve(m, online), todo)):
                names[m] = g
                if src != "offline":
                    con.execute("INSERT OR REPLACE INTO drug_names VALUES(?,?,?,?)", (m, g, src, time.time()))
        con.commit()
    drugs = []
    for m in meds:
        g = names.get(m)
        if g and not any(d["generic"] == g for d in drugs):
            drugs.append({"raw": m, "generic": g, "checked": not re.search(NOT_CHECKED, g)})
    checked = [d for d in drugs if d["checked"]]
    labels = labels_for(con, [d["generic"] for d in checked], online)
    drugs_all, drugs = drugs, checked
    alerts, seen = [], set()
    for a in drugs:
        lab = labels.get(a["generic"])
        if not lab:
            continue
        for b in drugs:
            if a is b:
                continue
            key = tuple(sorted((a["generic"], b["generic"])))
            for section in ("boxed_warning", "contraindications", "drug_interactions", "warnings_and_cautions"):
                text = lab.get(section) or ""
                hits = []
                for t in _terms(b["generic"]):
                    if len(t) >= 3:
                        hits += _sentences(text, t)
                if section != "drug_interactions":  # outside the interactions section, only 'taken together' sentences
                    hits = [h for h in hits if TOGETHER.search(h)]
                if hits:
                    sev = severity(" ".join(hits)) if section != "boxed_warning" else "high"
                    if section == "contraindications":
                        sev = "high"
                    k2 = key + (section,)
                    if k2 in seen:
                        continue
                    seen.add(k2)
                    alerts.append({"a": a["generic"], "b": b["generic"], "a_raw": a["raw"], "b_raw": b["raw"],
                                   "section": section.replace("_", " "), "severity": sev,
                                   "text": " … ".join(dict.fromkeys(hits))[:900], "source": "FDA label of " + a["generic"]})
                    break
    order = {"high": 0, "moderate": 1, "low": 2}
    alerts.sort(key=lambda x: order[x["severity"]])
    # one alert per drug pair (keep the most severe wording)
    out, pairs = [], set()
    for x in alerts:
        k = tuple(sorted((x["a"], x["b"])))
        if k not in pairs:
            pairs.add(k)
            out.append(x)
    return drugs_all, out


def _days(d):
    try:
        return (dt.date.today() - dt.date.fromisoformat(str(d)[:10])).days
    except (TypeError, ValueError):
        return None


def scheduled(m):
    """A dialysis-unit order is standing only when it has a schedule ('[Mon, Wed, Sat]', 'Week interval 2'...)."""
    s = re.sub(r"[\[\]\s,;.-]", "", str(m.get("sched") or ""))
    return bool(s) and s.lower() not in ("none", "na", "0")


def reviews(home, hd, labs, drugs):
    """Review reminders (Epic 'BestPractice' style). home/hd: medication dicts from the chart; labs: chart labs;
    drugs: [{raw, generic}] from interactions()."""
    gen = {d["raw"]: d["generic"] for d in drugs}
    latest = {}
    for l in sorted(labs, key=lambda l: l["date"], reverse=True):
        if l.get("v") is not None and l["test"] not in latest:
            latest[l["test"]] = l
    if "Calcium (Corrected)" not in latest and "Calcium" in latest:
        latest["Calcium (Corrected)"] = latest["Calcium"]

    def L(t):
        """Latest value only if recent (2 months; PTH 100 days, it is quarterly) - an old result never triggers."""
        x = latest.get(t)
        if not x:
            return None
        age = _days(x["date"])
        return x["v"] if age is not None and age <= (100 if t == "PTH" else 62) else None

    def Ls(t):
        x = latest.get(t)
        return f"{x['v']} on {x['date']}" if x and L(t) is not None else "none in the last 2 months"
    out = []

    def add(sev, title, detail, med=None):
        out.append({"severity": sev, "title": title, "detail": detail, "med": med})

    allm = [(m, "home") for m in home] + [(m, "hd") for m in hd]
    names = [(m["med"], (gen.get(m["med"]) or m["med"]).lower(), where, m) for m, where in allm]
    for raw, g, where, m in names:
        age = _days(m.get("entry_date"))
        sched = str(m.get("sched") or "") + " " + str(m.get("dose") or "")
        since = f" (listed since {m['entry_date']}, {age} days)" if age is not None else ""
        if re.search(ANTIBIOTICS, g + " " + raw.lower()):
            add("high" if (age or 0) > 14 or age is None else "moderate", "Antibiotic still active – confirm course and stop date",
                f"{raw}{since}. Check indication, culture result and planned end date; stop if the course is complete.", raw)
        if re.search(IV_IRON, g + " " + raw.lower()) and scheduled(m):  # no schedule = not a standing order
            f, ts = L("Ferritin"), L("Transferrin Saturation")
            iron_txt = f"{raw}. Ferritin {Ls('Ferritin')} · TSAT {Ls('Transferrin Saturation')}. MOH range ferritin 200–800, TSAT 20–40."
            if (f and f > 800) or (ts and ts > 50):
                add("high", "Standing IV iron with high iron stores – consider holding", iron_txt, raw)
            elif ts and ts > 40:
                add("moderate", "Standing IV iron with TSAT above 40 % – review dose", iron_txt, raw)
            elif f is None and ts is None:
                add("moderate", "Standing IV iron without recent ferritin / TSAT", iron_txt, raw)
            else:
                add("low", "Standing IV iron – monthly review", iron_txt, raw)
        if re.search(ESA, g + " " + raw.lower()):
            hb = L("Hemoglobin")
            if hb and hb > 12:  # (Hb below 10 on an ESA is the usual titration situation - no reminder)
                add("high", "ESA with Hb above 12 g/dl – reduce or hold", f"{raw}. Hb {Ls('Hemoglobin')} (MOH 10–12).", raw)
            elif hb is None:
                add("low", "ESA without a recent Hb", f"{raw}. Hb {Ls('Hemoglobin')}.", raw)
        if re.search(ANTICOAG, g + " " + raw.lower()):
            extra = ""
            if re.search(r"rivaroxaban|dabigatran|edoxaban", g):
                extra = " This agent is generally avoided in patients on dialysis."
            if "warfarin" in g:
                extra = " Check the latest INR."
            add("moderate", "Long-term anticoagulation – review indication, duration and bleeding risk",
                f"{raw}{since}.{extra}", raw)
        if re.search(r"metformin", g):
            add("high", "Metformin in a dialysis patient", f"{raw}. Contraindicated in ESRD (lactic acidosis).", raw)
        if re.search(r"ibuprofen|diclofenac|naproxen|ketorolac|meloxicam|celecoxib", g):
            add("moderate", "NSAID in a dialysis patient", f"{raw}. Raises bleeding and potassium risk, and harms residual renal function.", raw)
        if re.search(r"glibenclamide|glyburide", g):
            add("high", "Glibenclamide in ESRD", f"{raw}. Long-acting renally cleared sulfonylurea – high hypoglycaemia risk.", raw)
        if re.search(r"gabapentin|pregabalin", g):
            add("low", "Gabapentinoid – check the dialysis dose", f"{raw}. Renally cleared; dose after dialysis and keep it low.", raw)
        ca, p, pth, k = L("Calcium (Corrected)"), L("Phosphorus"), L("PTH"), L("Potassium")
        if re.search(r"cinacalcet", g):
            if ca and ca < 8.42:
                add("high", "Cinacalcet with low calcium – reduce or hold", f"{raw}. Corrected Ca {Ls('Calcium (Corrected)')} (MOH 8.42–10).", raw)
            if pth and pth < 150:
                add("moderate", "Cinacalcet with PTH below 150 – reduce dose", f"{raw}. PTH {Ls('PTH')} (MOH 150–600).", raw)
        if re.search(r"alfacalcidol|calcitriol|paricalcitol", g):
            if (ca and ca > 10) or (p and p > 5.5):
                add("moderate", "Active vitamin D with high Ca or P",
                    f"{raw}. Corrected Ca {Ls('Calcium (Corrected)')}, P {Ls('Phosphorus')} (MOH Ca 8.42–10, P 2.5–5.5).", raw)
            if pth and pth < 150:
                add("moderate", "Active vitamin D with PTH below 150 – reduce or hold", f"{raw}. PTH {Ls('PTH')}.", raw)
        if re.search(r"calcium carbonate|calcium acetate", g) and ca and ca > 10:
            add("moderate", "Calcium-based binder with high calcium – switch to a non-calcium binder",
                f"{raw}. Corrected Ca {Ls('Calcium (Corrected)')} (MOH 8.42–10).", raw)
        if re.search(BINDERS, g):
            if p is not None and p < 2.5:
                add("moderate", "Phosphate binder with phosphorus below 2.5 – reduce or stop",
                    f"{raw}. P {Ls('Phosphorus')} (MOH 2.5–5.5).", raw)
            elif p is not None and p < 3.0:
                add("low", "Phosphate binder with low-normal phosphorus – consider reducing", f"{raw}. P {Ls('Phosphorus')}.", raw)
            elif p is not None and p > 5.5:
                add("low", "Phosphorus above 5.5 on a binder – check dose, timing with meals, adherence and diet",
                    f"{raw}. P {Ls('Phosphorus')}.", raw)
        if re.search(r"spironolactone|eplerenone|pril\b|sartan", g) and k and k > 5.5:
            add("high", "Potassium-raising drug with K above 5.5", f"{raw}. K {Ls('Potassium')} (3.5–5.5).", raw)
        if re.search(r"prazole", g) and age and age > 365:
            add("low", "Proton pump inhibitor for over a year – consider deprescribing", f"{raw}{since}.", raw)
        if re.search(r"cholecalciferol|ergocalciferol", g) and re.search(r"50,?000", sched + raw) and age and age > 90:
            add("low", "High-dose vitamin D for over 3 months – check 25-OH vitamin D", f"{raw}{since}.", raw)
    # an out-of-range lab with the usual treatment NOT on the list
    on = lambda rx: any(re.search(rx, g + " " + raw.lower()) for raw, g, where, m in names
                        if not re.search(IV_IRON, g + " " + raw.lower()) or scheduled(m))
    hb, f, ts = L("Hemoglobin"), L("Ferritin"), L("Transferrin Saturation")
    ca, p, pth, k = L("Calcium (Corrected)"), L("Phosphorus"), L("PTH"), L("Potassium")
    # only when that medication list exists in the extracts - otherwise 'not on the list' means 'not extracted'
    if hd and hb and hb < 10 and not on(ESA):
        add("moderate", "Hb below 10 g/dl and no ESA on the medication list", f"Hb {Ls('Hemoglobin')} (MOH 10–12).")
    if hd and ((f and f < 200) or (ts and ts < 20)) and not on(IV_IRON):
        add("moderate", "Low iron stores and no IV iron on the list",
            f"Ferritin {Ls('Ferritin')} · TSAT {Ls('Transferrin Saturation')} (MOH ferritin 200–800, TSAT 20–40).")
    if home and p and p > 5.5 and not on(BINDERS):
        add("moderate", "Phosphorus above 5.5 and no phosphate binder on the list", f"P {Ls('Phosphorus')} (MOH 2.5–5.5).")
    if (home or hd) and pth and pth > 600 and not on(r"cinacalcet|etelcalcetide|alfacalcidol|calcitriol|paricalcitol"):
        add("moderate", "PTH above 600 and no cinacalcet / active vitamin D on the list", f"PTH {Ls('PTH')} (MOH 150–600).")
    if ca and ca < 8.42 and not on(r"calcium carbonate|calcium acetate|alfacalcidol|calcitriol|paricalcitol"):
        add("low", "Low corrected calcium and no calcium / active vitamin D on the list", f"Corrected Ca {Ls('Calcium (Corrected)')}.")
    if k and k > 5.5 and not on(r"spironolactone|eplerenone|pril\b|sartan"):
        add("low", "Potassium above 5.5 – review diet, dialysate and other causes", f"K {Ls('Potassium')}.")
    if on(BINDERS) and L("Phosphorus") is None:
        add("low", "On a phosphate binder without a phosphorus result in the last 2 months", "")
    # duplicate therapy
    groups = [("Two proton pump inhibitors", r"prazole"), ("Two ARBs / ACE inhibitors", r"sartan|pril\b"),
              ("Two statins", r"statin"), ("Two beta-blockers", r"olol|carvedilol"),
              ("Two anticoagulants", ANTICOAG), ("Dual antiplatelet therapy – review duration", r"clopidogrel|ticagrelor|prasugrel|aspirin")]
    for title, rx in groups:
        hits = sorted({raw for raw, g, where, m in names if re.search(rx, g)})
        if len(hits) >= 2:
            add("moderate", title, " + ".join(hits))
    order = {"high": 0, "moderate": 1, "low": 2}
    out.sort(key=lambda x: order[x["severity"]])
    return out
