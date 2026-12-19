"""Filter, score, dedupe (within the day and across days) and write the daily Excel file."""
from .config import COUNTRY, SLUG, CODES, LOCAL_LANGS, LOCAL_STOP, LOCAL_FLUENT, NOT_COUNTRY, LOCAL_TITLE_TERMS as LT
import json, os, re, csv, html, datetime as dt
from collections import Counter
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BERLIN = ZoneInfo("Europe/Berlin")
MIN_JOBS, MAX_H, KEEP_DAYS = 50, 48, 21
SITES = ["LinkedIn", "Indeed", "Glassdoor"]

# Resume-based match scoring (Mahima: SAP BODS/LTMC/LSMW migration ECC->S/4, master data at KWS, SQL/Python/Power BI)
SKILLS = [  # (label, regex, weight)
 ("SAP BODS", r"\bbods\b|data ?services", 12), ("Data migration", r"data ?migration|datenmigration|migrat", 10),
 ("Master data", r"master ?data|stammdaten|\bmdm\b|\bmdg\b", 10), ("S/4HANA", r"s/?4 ?hana|s4h", 8),
 ("LTMC / Migration Cockpit", r"ltmc|migration cockpit", 8), ("ETL", r"\betl\b|extract,? transform", 8),
 ("SAP", r"\bsap\b", 6), ("SQL", r"\bsql\b", 6), ("LSMW", r"lsmw", 6), ("Material master", r"material ?master|materialstamm", 6),
 ("ABAP", r"\babap\b", 5), ("IDoc", r"idoc", 5), ("Python", r"python", 5), ("Power BI", r"power ?bi", 5),
 ("Data quality", r"data quality|datenqualit", 5), ("Data governance", r"data governance|daten-?governance", 5),
 ("ECC", r"\becc\b", 4), ("Data integration", r"data integration|datenintegration|schnittstell", 4),
 ("Data cleansing", r"cleansing|bereinigung|data cleaning", 3), ("Cutover", r"cutover", 3),
 ("Classification", r"classification|klassifizierung|characteristics|merkmale", 3), ("BAPI", r"\bbapi\b", 3),
 ("Excel", r"excel", 2), ("Validation / reconciliation", r"reconciliation|validation|validierung|abgleich", 2),
]
CAT_PTS = {"SAP Data Migration": 20, "SAP BODS / ETL": 20, "Master Data Management": 18, "SAP Integration": 12,
           "Data Analyst / BI": 12, "SAP Consulting (other)": 8}

def match(title, desc, cat, lvl, tier):
    t, d = title.lower(), (desc or "").lower()
    hits, pts = [], 0
    for label, rx, w in SKILLS:
        if re.search(rx, t): hits.append(label); pts += w * 2
        elif re.search(rx, d): hits.append(label); pts += w
    skill = min(pts / 50, 1) * 55
    lv = 15 if lvl.startswith("Entry") else 12 if "yrs required" in lvl else 8
    lang = {1: 10, 2: 5}.get(tier, 0)
    if not desc: skill *= 0.8  # title-only evidence
    return round(skill + CAT_PTS.get(cat, 8) + lv + lang), ", ".join(hits[:8])

CATS = [  # first match wins
 ("SAP BODS / ETL", r"\bbods\b|data ?services|\betl\b|informatica|talend"),
 ("SAP Data Migration", r"migration|migrat|s/?4 ?hana.*(data|daten)|(data|daten).*s/?4|ltmc|lsmw|syniti"),
 ("Master Data Management", r"master ?data|stammdaten|\bmdm\b|\bmdg\b|data governance|data quality|datenqualit|product data|\bpim\b|" + LT["master"]),
 ("SAP Integration", r"sap.*(integrat|btp|cpi|\bpi/?po\b|schnittstell|\bedi\b|idoc)|(integrat|schnittstell|\bedi\b|\beai\b).*sap|integration (consultant|engineer|specialist|developer)"),
 ("Data Analyst / BI", r"data analy|datenanaly|business intelligence|\bbi\b|analytics|reporting|power ?bi|data engineer|analytics engineer|" + LT["analyst"]),
 ("SAP Consulting (other)", r"\bsap\b|s/?4 ?hana|\becc\b|\babap\b"),
]
NOT_FT = (r"werkstudent|working student|studentische|\bintern\b|internship|praktik|ausbildung|azubi|teilzeit|part[- ]time|minijob|thesis|"
          r"abschlussarbeit|bachelorand|masterand|freelance|freiberuf|" + LT["not_ft"])
ENTRY_T = r"junior|\bjr\b|entry|einsteiger|berufseinst|graduate|absolvent|trainee|associate|young professional|career start|" + LT["entry"]
SENIOR_T = r"senior|\bsr\b|\blead\b|leiter|leitung|\bhead\b|principal|director|direktor|chief|\bvp\b|\bstaff\b|architect|architekt|teamlead|team lead|expert(e|in)?\b|manager"
SENIOR_OK = r"master data manager|junior.*manager|associate.*manager"
YEARS_RX = [r"(\d+)\s*\+?\s*(?:-|–|to|bis|à|tot|till)?\s*\d*\s*(?:\+\s*)?(?:years|yrs|jahre|ans|jaar|år)\b[^.\n]{0,40}(?:experience|erfahrung|berufserfahrung|expérience|ervaring|erfarenhet)",
            r"(?:at least|minimum of|mindestens|min\.|au moins|minimaal|minst)\s*(\d+)\s*(?:years|jahre|ans|jaar|år)"]
MULTI_YEARS = r"mehrjährige|langjährige|several years|many years|extensive experience|umfangreiche (berufs)?erfahrung|proven track record of \d|plusieurs années|meerdere jaren|flera års"
LOCAL_STOP_SET = set(LOCAL_STOP.split())
EN_STOP = set("and the with for we you are a an to of on in our your is be will as at or this who skills experience team".split())

def clean(s): return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", s or ""))).strip()

def desc_lang(d, title):
    w = re.findall(r"[a-zäöüßåéèàçë]+", (d or title).lower())
    if not LOCAL_STOP_SET:  # English-speaking job market: every posting counts as English
        return "en"
    loc, en = sum(x in LOCAL_STOP_SET for x in w), sum(x in EN_STOP for x in w)
    return "en" if en > loc else "local"


def lang_fit(d, title, declared=None):
    """1 = English posting, no fluent local language asked (main list); 3/4 = needs the local language (reference tab)."""
    dl = desc_lang(d, title)
    fluent = bool(re.search(LOCAL_FLUENT, (d or "").lower()))
    if dl == "en" and not fluent: return 1, "English - no local language required"
    if dl == "en": return 3, f"English posting - fluent {LOCAL_LANGS} required"
    return 4, f"Posting in {LOCAL_LANGS.split(',')[0].split(' or ')[0]}/local language"


def level(title, d, years_field=None, src_level=None):
    t = title.lower()
    if re.search(ENTRY_T, t): return True, "Entry/Junior (title)"
    if re.search(SENIOR_T, t) and not re.search(SENIOR_OK, t): return False, "Senior/lead title"
    yrs = []
    if years_field: 
        try: yrs.append(int(float(years_field)))
        except: pass
    for rx in YEARS_RX: yrs += [int(m) for m in re.findall(rx, (d or "").lower()) if m.isdigit() and int(m) < 20]
    if yrs and min(yrs) >= 4: return False, f"Requires {min(yrs)}+ yrs"
    if not yrs and re.search(MULTI_YEARS, (d or "").lower()): return False, "Requires several years"
    if yrs: return True, f"{min(yrs)} yrs required"
    if src_level and re.search(r"entry|associate|einstieg", src_level.lower()): return True, f"Entry ({src_level})"
    return True, "Level not stated"

def norm_title(t):
    t = re.sub(r"\((?:[^)]*\b(?:m|w|d|f|x|all|gn|div|genders?)\b[^)]*)\)", " ", t.lower())
    t = re.sub(r"\*in\b|:in\b", "", t)
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9äöüß ]+", " ", t)).strip()

def norm_co(c):
    c = re.sub(r"\b(gmbh|ag|se|kg|co|mbh|inc|llc|ltd|group|gruppe|sa|sas|sarl|s a r l|bv|b v|nv|n v|ab|limited|holding|sweden|sverige|netherlands|nederland|luxembourg)\b", " ", (c or "").lower())
    c = re.sub(r"[^a-z0-9äöüß ]+", " ", c).split()
    return c[0] if c else ""


SENIOR_LEVELS = r"mid-senior|director|executive|senior"


def is_full_time(r):
    t = (r.get("job_type") or "").lower().replace("_", "").replace("-", "").replace(" ", "")
    if not t:
        return True
    return "fulltime" in t or "vollzeit" in t or not re.search(r"parttime|teilzeit|intern|contract|temporary|freelance", t)


def build(records, seen_keys, out_dir, today=None, log=print):
    now = dt.datetime.now(BERLIN)
    stamp = today or now.strftime("%Y-%m-%d")
    stats = Counter(raw=len(records))
    merged, kept, needs_local = {}, [], []
    for r in records:
        title = (r.get("title") or "").strip()
        h = r.get("hours")
        if h is not None and r.get("within24") and h > 24:
            h = 23.9  # site-side 24h filter; posting date has no time of day
        if not title or h is None or h > MAX_H:
            stats["older_than_48h_or_no_date"] += 1; continue
        if re.search(NOT_COUNTRY, (r.get("loc") or "").lower()) or (r.get("country") and str(r["country"]).upper() not in CODES):
            stats["outside_country"] += 1; continue
        tl = title.lower()
        if re.search(NOT_FT, tl) or not is_full_time(r):
            stats["not_full_time"] += 1; continue
        cat = next((c for c, rx in CATS if re.search(rx, tl)), None)
        if not cat:
            stats["irrelevant_title"] += 1; continue
        src_level = r.get("level")
        if src_level and re.search(SENIOR_LEVELS, src_level.lower()) and not re.search(ENTRY_T, tl):
            stats["not_entry_level"] += 1; continue
        ok, lvl = level(title, r.get("desc"), None, src_level)
        if not ok:
            stats["not_entry_level"] += 1; continue
        tier, lang = lang_fit(r.get("desc"), title)
        k = (norm_title(title), norm_co(r.get("company")))
        key = "|".join(k)
        if key in seen_keys:
            stats["already_sent_on_earlier_day"] += 1; continue
        if k in merged:
            stats["duplicates_merged"] += 1; e = merged[k]
            e["links"].setdefault(r["src"], r["url"])
            e["h"] = min(e["h"], h)
            if len(r.get("desc") or "") > len(e["desc"]): e["desc"] = r["desc"]
            if tier < e["tier"]: e["tier"], e["lang"] = tier, lang
            continue
        e = dict(key=key, cat=cat, title=title, company=r.get("company") or "", loc=r.get("loc") or "", h=h,
                 posted=(r.get("posted") or "")[:10], links={r["src"]: r["url"]}, lvl=lvl, tier=tier, lang=lang, desc=r.get("desc") or "")
        merged[k] = e
        (needs_local if tier >= 3 else kept).append(e)

    for e in kept + needs_local:
        e["score"], e["skills"] = match(e["title"], e["desc"], e["cat"], e["lvl"], e["tier"])

    kept.sort(key=lambda e: (e["h"] > 24, e["tier"], -e["score"]))
    eng24 = [e for e in kept if e["h"] <= 24]
    final = eng24 if len(eng24) >= MIN_JOBS else kept[:max(MIN_JOBS, len(eng24))]  # fill with English 24-48h postings only
    final.sort(key=lambda e: (-e["score"], e["h"]))
    needs_local.sort(key=lambda e: -e["score"])
    stats.update(english_friendly_24h=len(eng24), final=len(final), needs_local_language_ref=len(needs_local))

    os.makedirs(out_dir, exist_ok=True)
    xlsx = os.path.join(out_dir, f"Entry_Level_Jobs_{SLUG}_{stamp}.xlsx")
    _write_xlsx(xlsx, final, needs_local, stats, now)
    _append_history(os.path.join(out_dir, "history.csv"), stamp, final)

    cutoff = (now - dt.timedelta(days=KEEP_DAYS)).strftime("%Y-%m-%d")
    new_seen = {k: v for k, v in seen_keys.items() if v >= cutoff}
    new_seen.update({e["key"]: stamp for e in final})
    summary = dict(date=stamp, total=len(final), stats=dict(stats),
                   english=sum(e["tier"] == 1 for e in final), local_ref=len(needs_local), country=COUNTRY,
                   strong=sum(e["score"] >= 70 for e in final),
                   avg=round(sum(e["score"] for e in final) / len(final)) if final else 0,
                   by_cat=dict(Counter(e["cat"] for e in final)),
                   by_site={s: sum(s in e["links"] for e in final) for s in SITES},
                   top=[{k: e[k] for k in ("score", "title", "company", "loc", "cat", "lang", "skills")} | {"url": next(iter(e["links"].values()))}
                        for e in final[:15]])
    log(f"final {len(final)} | {dict(stats)}")
    return xlsx, new_seen, summary


def _sheet(ws, items):
    ws.append(["#", "Match %", "Category", "Job title", "Company", "Location", "Posted", "Language fit", "Level",
               "Matched skills", "Found on"] + SITES)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
    for i, e in enumerate(items, 1):
        ws.append([i, e["score"], e["cat"], e["title"], e["company"], e["loc"], e["posted"], e["lang"], e["lvl"], e["skills"], ", ".join(e["links"])])
        for j, s in enumerate(SITES):
            if e["links"].get(s):
                c = ws.cell(row=i + 1, column=12 + j, value="Open"); c.hyperlink = e["links"][s]; c.font = Font(color="0563C1", underline="single")
        sc = ws.cell(row=i + 1, column=2); sc.font = Font(bold=True)
        sc.fill = PatternFill("solid", fgColor="C6EFCE" if e["score"] >= 70 else "FFEB9C" if e["score"] >= 50 else "F2F2F2")
        if e["tier"] == 1:
            ws.cell(row=i + 1, column=8).fill = PatternFill("solid", fgColor="E2EFDA")
    for col, w in zip(range(1, 16), [5, 9, 22, 56, 28, 22, 11, 34, 20, 40, 20, 9, 7, 8, 10]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "D2"; ws.auto_filter.ref = ws.dimensions


def _write_xlsx(path, final, needs_local, stats, now):
    wb = Workbook()
    ws = wb.active; ws.title = "Jobs"; _sheet(ws, final)
    _sheet(wb.create_sheet("Needs local language (ref)"), needs_local)
    s = wb.create_sheet("Summary")
    s.append(["Run (Berlin time)", now.strftime("%Y-%m-%d %H:%M")])
    for k, v in stats.items(): s.append([k, v])
    for c, _ in CATS: s.append([f"Category: {c}", sum(e["cat"] == c for e in final)])
    for src in SITES: s.append([f"Source: {src}", sum(src in e["links"] for e in final)])
    s.column_dimensions["A"].width = 36
    wb.save(path)


def _append_history(path, stamp, final):
    new = not os.path.exists(path)
    with open(path, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new: w.writerow(["date", "score", "title", "company", "location", "category", "language", "level", "sources", "url"])
        for e in final:
            w.writerow([stamp, e["score"], e["title"], e["company"], e["loc"], e["cat"], e["lang"], e["lvl"], "/".join(e["links"]), next(iter(e["links"].values()))])
