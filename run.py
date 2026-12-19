"""Daily entry-level job digest (country set in digest/config.py). Usage: python run.py [--no-email] [--from-file raw.json]"""
import json, os, sys
from digest import fetch, build, notify

TERMS = ["Junior Data Analyst", "Data Analyst", "SAP Data Migration", "SAP BODS", "SAP Integration", "Master Data Management"]
EXTRA_TERMS = ["Junior SAP Consultant", "SAP MDG", "ETL Developer", "Business Intelligence Analyst", "Data Governance", "Junior Data Engineer"]
STATE = "state/seen.json"


def load_seen():
    try:
        return json.load(open(STATE)).get("keys", {})
    except Exception:
        return {}


def collect(terms, log):
    recs = []
    for t in terms:
        log(f"Searching '{t}'")
        recs += fetch.jobspy_search(t, log=log)
    return recs


def main():
    notes, log = [], print
    os.makedirs("outputs/raw", exist_ok=True)
    if "--from-file" in sys.argv:
        records = json.load(open(sys.argv[sys.argv.index("--from-file") + 1]))
    else:
        records = collect(TERMS, log)
    seen = load_seen()
    xlsx, new_seen, summary = build.build(records, seen, "outputs", log=log)
    if summary["total"] < build.MIN_JOBS and "--from-file" not in sys.argv:
        log(f"Only {summary['total']} jobs - running extra searches")
        records += collect(EXTRA_TERMS, log)
        xlsx, new_seen, summary = build.build(records, seen, "outputs", log=log)
    json.dump(records, open("outputs/raw/last_run.json", "w"), ensure_ascii=False, default=str)
    from digest.config import SITES as ACTIVE
    active = {"linkedin": "LinkedIn", "indeed": "Indeed", "glassdoor": "Glassdoor"}
    by_src = {active[s]: sum(r["src"] == active[s] for r in records) for s in ACTIVE}
    for s, n in by_src.items():
        if n == 0:
            notes.append(f"{s} returned no postings today (blocked or no results).")
    if summary["total"] < build.MIN_JOBS:
        notes.append(f"Only {summary['total']} jobs met all filters today (target 50). No senior, part-time or older postings were added to pad the list.")
    json.dump({"keys": new_seen, "updated": summary["date"]}, open(STATE, "w"), indent=0)
    json.dump(summary, open("outputs/summary.json", "w"), ensure_ascii=False, indent=1)
    print(f"Raw postings per site: {by_src}")
    if "--no-email" not in sys.argv:
        notify.send(xlsx, summary, notes)


if __name__ == "__main__":
    main()
