"""Fetch fresh full-time postings (last 24h) for the configured country from LinkedIn, Indeed and Glassdoor (via JobSpy).

Every record is normalised to one schema:
  {src, title, company, loc, country, posted, hours, within24, url, desc, level, job_type}
"""
import json, re, time, random, datetime as dt
from .config import LOCATION, JOBSPY_COUNTRY, SITES

UTC = dt.timezone.utc
_UNUSED_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/126.0 Safari/537.36")


def _hours_since(value):
    """Hours since a date or datetime (date-only values count from midnight UTC)."""
    if value is None or value == "" or str(value) == "NaT":
        return None
    if isinstance(value, dt.datetime):
        d = value if value.tzinfo else value.replace(tzinfo=UTC)
    elif isinstance(value, dt.date):
        d = dt.datetime(value.year, value.month, value.day, tzinfo=UTC)
    else:
        s = str(value).replace("Z", "+00:00")
        try:
            d = dt.datetime.fromisoformat(s)
        except ValueError:
            return None
        if d.tzinfo is None:
            d = d.replace(tzinfo=UTC)
    return max((dt.datetime.now(UTC) - d).total_seconds() / 3600, 0)


def _clean(v):
    if v is None:
        return None
    s = str(v)
    return None if s in ("nan", "None", "NaT") else s


def jobspy_search(term, sites=tuple(SITES), per_site=30, log=print):
    """One search term across the JobSpy sites. Each site is called separately so one block doesn't kill the rest."""
    from jobspy import scrape_jobs
    out = []
    for site in sites:
        kw = dict(site_name=[site], search_term=term, location=LOCATION, country_indeed=JOBSPY_COUNTRY,
                  results_wanted=per_site, hours_old=24, description_format="markdown", verbose=0)
        if site == "linkedin":
            kw.update(job_type="fulltime", linkedin_fetch_description=True)
        try:
            df = scrape_jobs(**kw)
        except Exception as e:  # blocked / rate limited / layout change
            log(f"  ! {site} '{term}': {type(e).__name__}: {str(e)[:120]}")
            continue
        n = 0
        for rec in df.to_dict("records"):
            title = _clean(rec.get("title"))
            url = _clean(rec.get("job_url"))
            if not title or not url:
                continue
            out.append(dict(
                src={"linkedin": "LinkedIn", "indeed": "Indeed", "glassdoor": "Glassdoor"}[site],
                title=title, company=_clean(rec.get("company")), loc=_clean(rec.get("location")),
                country=None, posted=_clean(rec.get("date_posted")), hours=_hours_since(rec.get("date_posted")),
                within24=True,  # the site itself filtered to the last 24 hours (hours_old=24)
                url=url, desc=_clean(rec.get("description")) or "",
                level=_clean(rec.get("job_level")), job_type=_clean(rec.get("job_type"))))
            n += 1
        log(f"  {site:9s} '{term}': {n}")
        time.sleep(random.uniform(2, 5))
    return out
