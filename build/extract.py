"""Extract and normalise the Bangladesh stocktake workbook into JSON for the web interface."""
import json, re, sys, collections, csv, os
import openpyxl

SRC = sys.argv[1]
OUT = sys.argv[2]
wb = openpyxl.load_workbook(SRC, data_only=True)


def s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = str(v).replace("\xa0", " ").strip()
    return "" if t.lower() in ("none", "n/a", "-", "na") else t


def num(v):
    t = s(v)
    if not t:
        return None
    m = re.search(r"-?\d+(?:[.,]\d+)?", t.replace(",", ""))
    return float(m.group()) if m else None


def year(v):
    m = re.search(r"(19[5-9]\d|20[0-3]\d)", s(v))
    return int(m.group()) if m else None


# ---------- CGIAR centres ----------
CENTERS = [
    ("IRRI", r"\bIRRI\b|International Rice Research|INGER"),
    ("CIMMYT", r"CIMMYT|International Maize and Wheat"),
    ("CIP", r"\bCIP\b|International Potato Center"),
    ("ICRISAT", r"ICRISAT"),
    ("ICARDA", r"ICARDA"),
    ("WorldFish", r"World ?Fish"),
    ("IWMI", r"IWMI|International Water Management"),
    ("IFPRI", r"IFPRI?\b|International Food Policy"),
    ("IITA", r"\bIITA\b"),
    ("HarvestPlus", r"HarvestPlus"),
    ("AfricaRice", r"AfricaRice|WARDA"),
    ("ILRI", r"\bILRI\b"),
    ("Alliance Bioversity–CIAT", r"Bioversity|\bCIAT\b"),
    ("CIFOR-ICRAF", r"ICRAF|CIFOR"),
]


def centers_in(text):
    return [n for n, p in CENTERS if re.search(p, text, re.I)]


# ---------- Developer normalisation ----------
PUBLIC = [
    ("BRRI", r"\bBRRI\b|Rice Research Institute"),
    ("BARI", r"\bBARI\b|Agricultural Research Institute|Agricultural Research institute"),
    ("BINA", r"\bBINA\b|Nuclear Agriculture"),
    ("BWMRI", r"BWMRI|Wheat (&|and) Maize"),
    ("BFRI", r"\bBFRI\b|Fisheries Research"),
    ("DoF", r"Department of Fisheries|\bDoF\b"),
    ("BADC", r"\bBADC\b|Agricultural Development Corporation"),
    ("BAU", r"\bBAU\b|Bangladesh Agricultural University"),
    ("GAU / BSMRAU", r"\bGAU\b|Gazipur Agricultural|BSMRAU|Bangabandhu"),
    ("BARC", r"\bBARC\b"),
    ("DAE", r"\bDAE\b"),
]
NGO = r"BRAC|Ayesha Abed|Shushilan"
PRIVATE_HINT = r"Ltd|Limited|Pvt|Co\.|Company|Seed|Agro|Bayer|Syngenta|Mahyco|Farm|Enterprise|Industries|International|Corp|Trading|Store|Services|Bhandar|Explorer|EnergyPac|Particle|Tinpata|Pratishthan|hatchery|Tropical|IDCOL|Agrotech|Agrovet|Malik|Byangora|Lily|Himadri|Apex|Excelor|DuPont|Golden Barn|Krishibid|Rising Sun|Neelsagar|McDonald|Macdonald|Namco|NAFCO|Beli|Sabuj|Suravi|Babylon|Chen|Sea Trade|Ganges|Nipa|Alamgir|Colonel|Northern|Siddique|Muktarpur|Amin"


def clean_company(t):
    t = re.sub(r"\(.*?\)", "", t)
    t = re.sub(r"\b(Bangladesh|Pvt|Ltd|Limited|Co|Company|Inc|Private)\b\.?", "", t, flags=re.I)
    t = re.sub(r"[.,]+", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    fixes = {"Winal Hi-Tech Seed": "Winall Hi-Tech Seed", "GETCO Agrovision": "GETCO Agro Vision",
             "Babylon Agri Science": "Babylon AgriScience", "Mitali Agro Seeds Industries": "Mitali Agro Seed Industries",
             "Macdonald": "McDonald Seeds", "North South": "North South Seed", "Ispahani Agro": "Ispahani Agro",
             "BRAC Seed and Agro Enterprise": "BRAC Seed & Agro Enterprise", "Petrochem": "Petrochem Agro Industries",
             "Petrochem Agro Industries": "Petrochem Agro Industries", "Mallika Seed": "Mallika Seed",
             "National Agri Care": "National Agricare Import & Export", "ACI": "ACI"}
    for k, v in fixes.items():
        if t.lower() == k.lower():
            return v
    if t.startswith("ACI "):
        return "ACI"
    if t.startswith("Bayer"):
        return "Bayer CropScience"
    if t.startswith("Metal"):
        return "Metal Agro"
    if t.startswith("GETCO"):
        return "GETCO"
    if t.startswith("Golden Barn"):
        return "Golden Barn"
    if t.startswith("Mitali"):
        return "Mitali Agro Seed Industries"
    if t.startswith("Tinpata"):
        return "Tinpata Seed"
    if t.startswith("Northern Seed"):
        return "Northern Seed"
    return t


def developer(raw):
    """Return (list of developer labels, sector)."""
    if not raw:
        return [], "Not stated"
    pub = [n for n, p in PUBLIC if re.search(p, raw)]
    if re.search(r"CIMMYT|CSISA", raw) and not pub:
        return ["CIMMYT / CSISA"], "CGIAR-led"
    if re.search(NGO, raw):
        if re.search(r"BRAC Seed", raw):
            return ["BRAC Seed & Agro Enterprise"], "NGO"
        ngo = "BRAC" if "BRAC" in raw else ("Ayesha Abed Foundation" if "Ayesha" in raw else "Shushilan")
        return pub + [ngo], ("Public" if pub else "NGO")
    if pub:
        return pub, "Public"
    if re.search(r"National fisheries", raw):
        return ["National fisheries system"], "Public"
    if re.search(PRIVATE_HINT, raw, re.I):
        return [clean_company(raw)], "Private"
    return [raw], "Other"


# ---------- Type simplification ----------
def type_simple(t, group):
    tl = t.lower()
    if not t:
        return "Not stated"
    if "landrace" in tl or "local" in tl and "cultivar" in tl or "native" in tl or "wild" in tl:
        return "Native / landrace"
    if "hybrid" in tl and "hyv" not in tl and "clonal hybrid-derived" not in tl:
        return "Hybrid"
    if "opv" in tl or "composite" in tl or "open-pollinated" in tl:
        return "OPV"
    if "hyv" in tl or "improved" in tl or "cultivar" in tl or "inbred" in tl or "selectively bred" in tl or "strain" in tl:
        return "HYV / improved"
    return "Other"


GROUP_LABEL = {
    "Rice": "Rice", "Potato & Sweet potato": "Potato & sweet potato", "Wheat": "Wheat", "Maize": "Maize",
    "PEANUT": "Groundnut", "Chickpea": "Chickpea", "LENTIL": "Lentil", "Fish: Carp": "Fish",
    "CROSS CUTTING": "Cross-cutting", "Natural Resource Management": "Natural resource management",
    "Crop Mechanization": "Mechanization",
}
TECH_GROUPS = {"Cross-cutting", "Natural resource management", "Mechanization"}

SEASONS = ["Aus", "Aman", "Boro"]


def seasonal(r, start):
    out = {}
    for i, k in enumerate(SEASONS):
        v = num(r[start + i])
        if v is not None:
            out[k] = v
    return out


# ---------- CGIAR role classification (SPIA-aligned) ----------
DIRECT, INDIRECT, DISSEM, LINKED, NONE = "Direct (development)", "Indirect (parent line)", "Dissemination", "CGIAR-linked", "None identified"

# Hand-assigned roles for technologies / practices (read case by case).
TECH_ROLES = {
    "791": (DIRECT, "CSRD is a CIMMYT-led programme that developed the climate services with BMD/DAE."),
    "792": (DIRECT, "SADMS was developed and is implemented by IWMI."),
    "794": (DISSEM, "WorldFish and CCAFS organised and ran Farmer Field Schools to spread climate-smart practices; the FFS approach itself is not CGIAR-developed."),
    "796": (DIRECT, "IRRI developed Rice Crop Manager (building on IRRI's SSNM work) with BRRI."),
    "797": (DIRECT, "CIMMYT developed the PANI app (with CSRD)."),
    "798": (DISSEM, "CIP project (BMZ-GIZ, 2021) introduced and promoted zero-tillage potato with straw mulch in southern Bangladesh."),
    "799": (DIRECT, "IRRI developed AWD and introduced it to Bangladesh in 2004."),
    "800": (DISSEM, "IWMI's SoLAR project supported the scaling and policy of solar irrigation; pumps are financed and installed by IDCOL."),
    "801": (DIRECT, "Approach developed through IWMI research under CPWF and WLE."),
    "802": (DIRECT, "Survey tool developed by WorldFish with the Norwegian Veterinary Institute."),
    "803": (DIRECT, "WorldFish-developed digital tool."),
    "804": (DIRECT, "WorldFish-developed field diagnostic kit."),
    "805": (DIRECT, "WorldFish-developed digital training (no further detail in the workbook)."),
    "806": (DIRECT, "WorldFish-developed digital tool (no further detail in the workbook)."),
    "807": (DIRECT, "IWMI developed the AI-based salinity forecast with IWM and IRRI."),
    "808": (DIRECT, "IWMI-developed survey module."),
    "809": (DIRECT, "IWMI-developed index-based insurance product."),
    "810": (DIRECT, "IWMI research on managed aquifer recharge."),
    "813": (LINKED, "BFRI technology; WorldFish named but its role is not described."),
    "816": (LINKED, "BFRI technology; WorldFish named but its role is not described."),
    "821": (LINKED, "BFRI technology; WorldFish named but its role is not described."),
    "822": (LINKED, "BFRI technology; WorldFish named but its role is not described (possibly the WorldFish carp genetic improvement programme)."),
    "833": (LINKED, "BFRI technology; WorldFish named but its role is not described."),
    "834": (LINKED, "BFRI technology; WorldFish named but its role is not described (possibly the WorldFish carp genetic improvement programme)."),
    "861": (DISSEM, "CIMMYT's CSISA-MI (2013–18) scaled axial flow pumps through private service providers."),
    "862": (DISSEM, "BARI machine developed in collaboration with CIMMYT; CSISA-MI scaled it. Could be Direct if CIMMYT co-designed it."),
    "863": (DISSEM, "CIMMYT conservation-agriculture initiatives promoted zero-till drills and strip tillage."),
    "865": (DISSEM, "CIMMYT partnered with a milling company to deliver whole-family training."),
    "866": (DISSEM, "HarvestPlus facilitated uptake of biofortified seed in BIeNGS districts."),
}

TEAM_POS = [
    (r"selection from CGIAR|CGIAR-developed|NARS[–-]CGIAR co-developed|CGIAR-origin", DIRECT),
    (r"crosses from CG\w*IAR progenitors|crosses from CGAIR|indirect", INDIRECT),
    (r"distributed/facilitated by CGIAR|facilitated by CGIAR", DISSEM),
]
TEAM_NEG = r"no (direct )?CGIAR|unrelated to CGIAR|native|introduced from developed|exotic|wild|non-released|private-sector|introduced from China"

LINE_CODES = r"^\s*(IR\s?\d|CIP|ICC[LV]|ICGV|ILL|ILX|CML|X95|LRIL|Nerica|ICCV|INGER|Annigeri|Borlaug)"


def classify(rid, is_tech, cg_raw, origin, line, parents, rel, efforts, nars_raw):
    """Return (centres, role, basis, reason, conflict)."""
    no_cg = bool(re.match(r"no (direct )?cgiar", cg_raw, re.I))
    cents = [] if no_cg else centers_in(cg_raw)
    if not cents and not no_cg:
        cents = centers_in(" ".join([nars_raw, efforts, origin if not is_tech else ""]))
    if is_tech:
        if rid in TECH_ROLES and cents:
            role, why = TECH_ROLES[rid]
            return cents, role, "Proposed (to verify)", why, ""
        if cents:
            return cents, LINKED, "Proposed (to verify)", "CGIAR centre named; role not described.", ""
        return cents, NONE, "", "", ""

    # 1) Team's release-classification column, when it names a CGIAR role
    for pat, role in TEAM_POS:
        if rel and re.search(pat, rel, re.I):
            if not cents:  # no CGIAR centre named anywhere: keep as None identified, but flag it
                return cents, NONE, "", "", f"Workbook release classification says “{rel[:90]}”, but no CGIAR centre is named for this entry. Kept as None identified."
            return cents, role, "Team classification", f"Workbook release classification: “{rel[:120]}”.", ""

    txt = " ".join([origin, cg_raw, efforts])
    conflict = ""
    if rel and re.search(TEAM_NEG, rel, re.I) and cents:
        conflict = f"Workbook release classification says “{rel[:90]}”, but the entry names {', '.join(cents)}."
    if not cents:
        return cents, NONE, "", "", ""

    # 2) Explicit SPIA 2025 labels recorded in the workbook text
    if re.search(r"SPIA (in)?direct contribution|SPIA records both", txt, re.I):
        if re.search(r"SPIA records both|(?<!in)direct contribution", txt, re.I):
            return cents, DIRECT, "Proposed (to verify)", "Workbook germplasm origin cites SPIA 2025: direct contribution.", conflict
        return cents, INDIRECT, "Proposed (to verify)", "Workbook germplasm origin cites SPIA 2025: indirect contribution (CGIAR line used as a parent).", conflict
    # Centre's role refers to a different, related entry (e.g. the improved strain, not the wild species)
    if re.search(r"for the separate|for the improved|applies to GIFT|separate CGIAR|separate WorldFish", cg_raw + " " + rel, re.I):
        return cents, LINKED, "Proposed (to verify)", "The CGIAR role recorded here refers to a separate improved strain or programme, not this entry itself.", conflict
    # 3) Read the germplasm origin, line, pedigree and CGIAR text
    IND_TXT = r"indirect|as a parent|parent(al)? (line|material|ances)|progenitor|ancestry|cross of earlier|cross using|BWMRI cross|mutant|mutation|gamma|irradiat|somaclon|derived from .*(variety|Binasola)"
    DIR_TXT = r"(?<!in)direct contribution|direct selection|(IRRI|CIMMYT|ICRISAT|ICARDA|CIP|WorldFish|AfricaRice|INGER)[-/ ,;]*(-?derived|origin|breeding|line|germplasm|supplied|heat|super|composite|population|material|Mexico|Lima|Peru)|^CIP\b|introduced to/evaluated|line introduced|cross made at ICARDA|crosses followed by selection|screening population|Contains IRRI genetic"
    if re.search(IND_TXT, txt, re.I):
        role, why = INDIRECT, "A CGIAR line or variety was used as a parent, progenitor or mutation source."
    elif re.search(DIR_TXT, txt, re.I) or re.search(LINE_CODES, line, re.I):
        role, why = DIRECT, "The released line is a CGIAR cross, line or selection (germplasm origin or line code)."
    elif re.search(r"\b(IR\d|CIP\d|ICC|ILL|K-850|CML|Borlaug|PASTOR|Nerica)", parents, re.I):
        role, why = INDIRECT, "The pedigree includes a CGIAR line as a parent."
    elif re.search(r"dissemination|scal(e|ing)|facilitat|distribut|management|conservation|ECOFISH", txt, re.I):
        role, why = DISSEM, "CGIAR role described as dissemination, management or scaling support."
    else:
        role, why = LINKED, "CGIAR centre named; its role is not stated."
        if re.search(r"Netherlands|holand|Germany|France|Denmark|USA|India|Scotland|UK|Taiwan|Philippines|Indonesia", origin, re.I):
            why = f"Variety originated outside CGIAR ({origin[:40]}); CGIAR centre named without a stated role."
    return cents, role, "Proposed (to verify)", why, conflict


ws = wb["BD_innovation_latest"]
rows = list(ws.iter_rows(values_only=True))
group = None
innov = []
for r in rows[3:]:
    r = list(r) + [None] * 70
    if not any(r[:50]):
        continue
    if r[0] is None and r[1] and not any(r[2:50]):
        group = GROUP_LABEL.get(s(r[1]), s(r[1]))
        continue
    nars_raw = s(r[35])
    cg_raw = s(r[36])
    efforts = s(r[37])
    is_tech = group in TECH_GROUPS
    origin = s(r[7])
    cents, role, rbasis, rwhy, rconf = classify(s(r[0]), is_tech, cg_raw, origin, s(r[8]), s(r[9]), s(r[10]), efforts, nars_raw)
    devs, sector = developer(nars_raw)
    traits = [s(r[i]) for i in (23, 24, 25, 26) if s(r[i])]
    rec = {
        "id": s(r[0]), "group": group, "sub": s(r[1]).title() if s(r[1]).isupper() else s(r[1]),
        "kind": "Technology / practice" if is_tech else "Variety / strain",
        "name": s(r[2]), "local": s(r[3]),
        "year": year(r[4]) or (year(r[5]) if is_tech else None), "yearRaw": s(r[4]),
        "firstAdopt": s(r[5]),
        "type": s(r[6]), "typeS": "Technology / practice" if is_tech else type_simple(s(r[6]), group),
        "origin": origin, "line": s(r[8]), "parents": s(r[9]), "relClass": s(r[10]),
        "yieldPot": seasonal(r, 11), "yieldFarm": seasonal(r, 14), "duration": seasonal(r, 17), "height": seasonal(r, 20),
        "traits": traits, "traitDesc": s(r[27]),
        "grainType": s(r[28]).capitalize(), "grainSize": s(r[29]), "aleurone": s(r[30]), "amylose": s(r[31]),
        "gi": s(r[32]), "nutrients": s(r[33]), "ecosystem": s(r[34]),
        "devRaw": nars_raw, "dev": devs, "sector": sector,
        "cgRaw": cg_raw, "centers": cents, "cgRole": role, "cgiar": bool(cents), "roleBasis": rbasis, "roleWhy": rwhy, "roleConflict": rconf,
        "efforts": efforts, "effortsWhere": s(r[38]), "scale": s(r[39]),
        "area": seasonal(r, 40), "districts": s(r[43]),
        "secRef": s(r[44]), "secAdopt": s(r[45]), "adoptSrc": s(r[46]), "dissem": s(r[47]),
    }
    a = sum(rec["area"].values()) if rec["area"] else None
    rec["areaTotal"] = a
    innov.append(rec)

# ---------- Trait tags (varieties/strains only) ----------
TRAITS = [
    ("Heat tolerance", r"\bheat"),
    ("Drought tolerance", r"\bdrought"),
    ("Salinity tolerance", r"\bsalin|\bsalt"),
    ("Submergence / flood tolerance", r"submerg|\bflood"),
    ("Cold tolerance", r"\bcold"),
    ("Short duration / early", r"short[- ]duration|\bearly"),
    ("Zinc, iron or other biofortification", r"\bzinc\b|\bzn\b|\biron\b|\bfe\b|biofortif|vitamin a|beta[- ]?carot|provitamin"),
    ("Disease or pest resistance", r"\bblast|\bblight|disease|\bpest|virus|\bbph\b|hopper|borer|\brust\b|\bwilt|insect|bacterial|fung"),
    ("Aromatic / premium grain", r"aromat|premium|fine[- ]grain|scented"),
]
for rec in innov:
    rec["traitTags"] = []
    if rec["kind"] != "Variety / strain":
        continue
    blob = " ".join(rec["traits"] + [rec["traitDesc"], rec["ecosystem"], rec["nutrients"]]).lower()
    rec["traitTags"] = [k for k, pat in TRAITS if re.search(pat, blob)]
print("trait tags:", collections.Counter(k for x in innov for k in x["traitTags"]))

# ---------- Team decisions from the role review workbook (optional 4th argument) ----------
if len(sys.argv) > 4 and os.path.exists(sys.argv[4]):
    rv = openpyxl.load_workbook(sys.argv[4], data_only=True)["Role review"]
    hdr = [c.value for c in rv[1]]
    iid, idec, icom = hdr.index("ID"), hdr.index("Team decision"), hdr.index("Team comment")
    DEC = {str(r[iid]): (str(r[idec]).strip(), s(r[icom])) for r in rv.iter_rows(min_row=2, values_only=True) if r[idec]}
    for rec in innov:
        if rec["id"] in DEC:
            dec, com = DEC[rec["id"]]
            rec["roleWhy"] = (f"Team review changed this from {rec['cgRole']}. " if dec != rec["cgRole"] else "Team review confirmed. ") + (com or "")
            rec["cgRole"], rec["roleBasis"], rec["roleConflict"] = dec, "Team review", ""
    print("team decisions applied:", len(DEC))

# ---------- Year provenance & external fills ----------
FILLS = {}
if len(sys.argv) > 3 and os.path.exists(sys.argv[3]):
    for f in csv.DictReader(open(sys.argv[3], encoding="utf-8")):
        FILLS[f["id"].strip()] = f
for rec in innov:
    f = FILLS.get(rec["id"])
    rec["flag"] = ""
    if rec["year"]:
        rec["yearSrc"] = "Workbook"
    elif f and f["year"].strip():
        rec["year"] = int(f["year"])
        rec["yearSrc"] = "Added (to verify)"
    elif rec["typeS"] == "Native / landrace" or re.match(r"(not applicable|landrace)", rec["yearRaw"], re.I) \
            or re.search(r"promising geno", rec["name"] + rec["local"], re.I):
        rec["yearSrc"] = "Not applicable"
    else:
        rec["yearSrc"] = "Missing"
    if f:
        rec["yearBasis"], rec["yearConf"], rec["yearUrl"], rec["yearNote"] = f["basis"], f["confidence"], f["source"], f["note"]
        if f["basis"] == "Flag":
            rec["flag"] = f["note"]

# ---------- Policies ----------
ws = wb["BD_Policies"]
prow = [list(r) + [None] * 12 for r in ws.iter_rows(values_only=True)]
pol, pgroup = [], None
PG = {"Rice": "Rice", "WHEAT": "Wheat", "PEANUT": "Groundnut", "Potato and sweet potato": "Potato & sweet potato",
      "IFPRI": "IFPRI (multi-sector)", "Chick pea": "Chickpea", "Maize": "Maize", "Lentil": "Lentil",
      "Tilapia": "Fish", "Hilsha fish": "Fish", "FISH/CARP": "Fish", "CROSS-CUTTING": "Cross-cutting"}


def status(t):
    tl = t.lower()
    if not tl:
        return "Not stated"
    if re.search(r"ongoing|active|scaling|expand|in progress|being implemented|continu", tl):
        return "Ongoing"
    if re.search(r"implemented|completed|in effect|adopted|approved|enacted|launched|signed|operational|establish", tl):
        return "Implemented / in effect"
    if re.search(r"draft|proposed|pipeline|planned|pilot", tl):
        return "Pilot / planned"
    return "Other"


for r in prow:
    if s(r[0]) in ("ID/SL. No.",) or not any(r[:11]):
        continue
    if s(r[0]) and not any(s(x) for x in r[1:11]):
        pgroup = PG.get(s(r[0]), s(r[0]))
        continue
    if not s(r[1]):
        continue
    cg = s(r[2])
    pol.append({
        "id": s(r[0]), "group": pgroup, "title": s(r[1]), "cgRaw": cg,
        "centers": [] if re.search(r"no direct CGIAR", cg, re.I) else (centers_in(cg + " " + s(r[3])) or (["CGIAR research programme"] if cg else [])),
        "efforts": s(r[3]), "influence": s(r[4]), "desc": s(r[5]),
        "topics": [t.strip().capitalize() for t in re.split(r";", s(r[6])) if t.strip()],
        "entity": s(r[7]), "crops": s(r[8]), "statusRaw": s(r[9]), "status": status(s(r[9])), "impact": s(r[10]),
    })

# ---------- Acronyms & definitions ----------
acr = []
for r in wb["Acronyms"].iter_rows(min_row=4, values_only=True):
    if r[1] and r[2]:
        acr.append([s(r[1]), s(r[2])])
defs = []
for r in wb["Definitions"].iter_rows(values_only=True):
    for c in r:
        t = s(c)
        if "–" in t and len(t) > 40:
            k, v = t.split("–", 1)
            defs.append([k.strip(), v.strip()])

# ---------- Stakeholder workshop (optional 5th argument) ----------
WS = None
if len(sys.argv) > 5 and os.path.exists(sys.argv[5]):
    WS = json.load(open(sys.argv[5], encoding="utf-8"))
    nz = lambda x: re.sub(r"[^a-z0-9]", "", x.lower())
    byname = {nz(x["name"]): x for x in innov}
    def find(ref):
        k = nz(ref)
        if k in byname: return byname[k]
        hits = [x for kk, x in byname.items() if kk.startswith(k[:40]) and len(k) > 12]
        return hits[0] if len(hits) == 1 else None
    unmatched = []
    for g in WS["groups"]:
        for vv in g["varieties"]:
            rec = find(vv["ref"]); vv["id"] = rec["id"] if rec else None
            if not rec: unmatched.append(vv["ref"]); continue
            w = rec.setdefault("workshop", {"group": g["tab"], "potential": False, "share": "", "season": "", "scaling": "", "notes": []})
            w["potential"] = True; w["share"] = vv["label"]; w["season"] = vv["season"] or ""; w["scaling"] = vv["scaling"] or ""
            if vv["note"]: w["notes"].append(vv["note"])
        for ref, note in g["mentions"]:
            rec = find(ref)
            if not rec: unmatched.append(ref); continue
            w = rec.setdefault("workshop", {"group": g["tab"], "potential": False, "share": "", "season": "", "scaling": "", "notes": []})
            if "Potential" in note: w["potential"] = True
            w["notes"].append(note.replace(" (workshop)", ""))
    # register counts beside the workshop tally
    def regcount(label):
        if label == "Potato": return sum(1 for x in innov if x["group"] == "Potato & sweet potato" and "sweet" not in x["sub"].lower() and "sweet" not in x["name"].lower() and "mishti" not in x["name"].lower())
        if label == "Sweet potato": return sum(1 for x in innov if x["group"] == "Potato & sweet potato" and ("sweet" in x["sub"].lower() or "mishti" in x["name"].lower()))
        return sum(1 for x in innov if x["group"] == label)
    WS["counts"] = [[a_, n_, regcount(r_)] for a_, n_, r_ in WS["counts"]]
    print("workshop links:", sum(1 for x in innov if x.get("workshop")), "unmatched:", unmatched)
for x in innov:
    x.setdefault("workshop", None)

json.dump({"asOf": "20 September 2026", "workshop": WS, "innovations": innov, "policies": pol, "acronyms": acr, "definitions": defs},
          open(OUT, "w"), ensure_ascii=False, separators=(",", ":"))

# ---------- report ----------
C = collections.Counter
print("innovations", len(innov), "policies", len(pol), "acr", len(acr), "defs", len(defs))
print(C(x["group"] for x in innov))
print(C(x["sector"] for x in innov))
print(C(x["typeS"] for x in innov))
print(C(x["cgRole"] for x in innov))
print(C(c for x in innov for c in x["centers"]))
print(C(d for x in innov for d in x["dev"]).most_common(25))
print(C(x["group"] for x in pol)); print(C(x["status"] for x in pol)); print(C(c for x in pol for c in x["centers"]))
print(C(x["yearSrc"] for x in innov)); print("years", min(x["year"] for x in innov if x["year"]), max(x["year"] for x in innov if x["year"]), sum(1 for x in innov if not x["year"]))
print("other devs", [x["devRaw"] for x in innov if x["sector"] == "Other"])
