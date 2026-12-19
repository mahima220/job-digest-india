# Daily entry-level job digest – India (free, GitHub Actions)

Every morning at about 08:15 Berlin time (12:45 India time) this repo searches **LinkedIn, Indeed, Glassdoor** for **full-time, entry-level** jobs in India posted in the **last 24 hours** for:
Data Analyst, SAP Data Migration, SAP BODS, SAP Integration, Master Data Management.

It then:
- keeps only India, full-time, entry-level roles (junior/entry titles, or no senior/lead/manager/architect title and at most 3 years required)
- **Language:** postings here are almost all in English, so every job counts as English, except jobs that demand fluent Tamil, Telugu, Japanese or another language (Hindi is not counted against a job). Those go to a separate reference tab and never count toward the 50
- removes duplicates across sites, and never sends a job that was already sent on an earlier day (record kept 21 days in `state/seen.json`)
- gives every job a 0-100 match score against the resume, with the matched skills
- emails the Excel file and saves it in `outputs/`, plus a running `outputs/history.csv`
- if fewer than 50 jobs pass, runs extra searches and then adds English postings from 24-48 hours ago; it never pads with senior, part-time or other-language postings

Country settings (sites, language rules, excluded neighbouring countries) are in `digest/config.py`.
## One-time setup (about 10 minutes)

1. **Create a repository** on GitHub (private is fine), for example `job-digest-india`.
2. **Upload these files** (Add file → Upload files, then drag in everything from this folder, including the `.github` folder) and commit.
3. **Make a Gmail app password** (so the script can send you email):
   Google Account → Security → turn on 2-Step Verification → search "App passwords" → create one named "job digest" → copy the 16-character password.
4. **Add three secrets**: repo → Settings → Secrets and variables → Actions → New repository secret
   - `GMAIL_USER` – your Gmail address
   - `GMAIL_APP_PASSWORD` – the 16-character app password
   - `MAIL_TO` – where to send the digest (optional; defaults to `GMAIL_USER`)
5. **Allow the workflow to save files**: Settings → Actions → General → Workflow permissions → "Read and write permissions" → Save.
6. **Test it now**: Actions tab → "Daily entry-level job digest (India)" → Run workflow. It takes 10-25 minutes. The Excel file arrives by email and also appears in `outputs/` and under the run's Artifacts.

After that it runs by itself every day.

## Good to know

- **Timing:** GitHub starts scheduled runs late at busy times (often 5-30 minutes), so the email usually arrives between 08:30 and 09:00.
- **Blocking:** LinkedIn (and Glassdoor where used) sometimes block requests from GitHub's servers. The run carries on with the other sites and the email says which site returned nothing. Indeed is usually the most reliable.
- **Fewer than 50:** if the filters leave fewer than 50 jobs, the run tries extra searches (Junior SAP Consultant, SAP MDG, ETL Developer, BI Analyst, Data Governance, Junior Data Engineer). It never pads the list with senior, part-time or older postings.
- **Change searches or scoring:** search terms are at the top of `run.py`; skills and weights for the match score are in `SKILLS` in `digest/build.py`.
- **Test locally:** `pip install -r requirements.txt` then `python run.py --no-email`.