# Opportunity Finder

Collects **job vacancies, consultancies and firm tenders** in climate & environment, disaster risk & resilience, and water/agriculture/food from many official public sources, and saves them to one Excel file each run, with new items highlighted.

It only uses official feeds, APIs, and your own job-alert emails. It never scrapes websites whose terms forbid automated access.

## Sources

| # | Source | What it covers | Sign-up needed |
|---|---|---|---|
| 1 | [ReliefWeb Jobs API](https://apidoc.reliefweb.int/) | UN agencies (UNICEF, FAO, WFP, IOM…), NGOs, donors | Free approved `appname` |
| 2 | [UN Careers job feed](https://careers.un.org/jobfeed) | UN Secretariat incl. UNEP, UN-Habitat, UNDRR, ESCAP | No |
| 3 | [UNDP procurement RSS](https://procurement-notices.undp.org/proc_notices_rss_feed.cfm) | Individual consultant calls and firm tenders, per country | No |
| 4 | [World Bank procurement notices API](https://financesone.worldbank.org/api-explorer?id=DS00979) | Consulting notices (individual consultants, firm EOIs) | No |
| 5 | [EU TED search API](https://docs.ted.europa.eu/api/latest/search.html) | EU-funded service tenders (environment, forestry, studies) | No |
| 6 | Organisation job boards | Any organisation using Greenhouse, Lever, Workable, SmartRecruiters or Ashby | No |
| 7 | Any RSS/Atom feed | Government vacancy pages (e.g. Bhutan RCSC), Google Alerts | No |
| 8 | Job-alert emails in your inbox | SEEK, Jora, Devex, UNGM, LinkedIn, Impactpool, Indeed… | Email app password |

Sites such as SEEK, Jora, UNGM, Devex and LinkedIn have no public feed and forbid scraping in their terms, so they are covered by reading the alert emails they send you (source 8), in read-only mode.

## Setup

1. **Install Python 3.8+** from [python.org](https://www.python.org/downloads/). On Windows, tick *Add python.exe to PATH*.
2. **Install the Excel library** (without it, results are saved as CSV):
   ```bash
   pip install -r requirements.txt
   ```
3. **First run**: creates `config.json` (from the same defaults as `config.example.json`) and a `results/` folder:
   ```bash
   python opportunity_finder.py --open      # Windows: py opportunity_finder.py --open
   ```
4. **Edit `config.json`**: your fields and keywords, `countries`, `home_places`, which `sources` and `keep_types` to use. Keep the JSON quotes and commas intact.
5. **ReliefWeb**: request a free appname at [apidoc.reliefweb.int](https://apidoc.reliefweb.int/) and put it in `reliefweb_appname`.
6. **Job-alert emails** (optional):
   - Create job alerts on SEEK, Jora, Devex, UNGM, LinkedIn, etc., delivered to one mailbox.
   - Gmail: enable 2-step verification and create an *App password* at myaccount.google.com/apppasswords. Outlook: set `imap_server` to `outlook.office365.com`.
   - Fill in `email_alerts.email`, and either `email_alerts.app_password` or the environment variable `OPPFINDER_EMAIL_PASSWORD`.
   - Add any other alert sender to `senders` (`"word in sender address": "Label"`).
7. **Google Alerts** (optional): at google.com/alerts create alerts (e.g. *consultancy climate Bhutan*), set *Deliver to: RSS feed*, and add each feed to `rss_feeds` with `"mode": "all"`.
8. **Organisation boards** (optional): if an organisation's careers link looks like `jobs.lever.co/NAME` or `job-boards.greenhouse.io/NAME`, add `NAME` under that platform in `org_job_boards`.

## Reading the results

Each run writes `results/opportunities_YYYY-MM-DD.xlsx`:

- **Yellow rows** are new since the last run.
- The **All** tab has everything. There are also **Consultancies**, **Staff jobs** and **Firm tenders** tabs.
- Columns include Scope (your countries / international-remote), Field, Closing date, Days left, Relevance and keyword matches. Use the filter arrows to sort and filter.
- **Sources** tab: whether each source worked, how many notices it checked and how many it kept. Check it when something seems missing.
- *Check manually* / *From your alert* mark items from feeds or alerts whose titles don't contain your keywords (e.g. "Vacancy Announcement").

## Running it automatically

- **Windows**: Task Scheduler → *Create Basic Task* → weekly → *Start a program*: `py`, argument `opportunity_finder.py`, *Start in*: this folder.
- **Mac/Linux**: `crontab -e`, then add for example
  `0 8 * * 1 cd /path/to/opportunity_finder && python3 opportunity_finder.py`

## Privacy

`config.json` (which may hold your email password), `seen_ids.json` and `results/` are listed in the repo's `.gitignore` and are never committed. Only `config.example.json` is tracked.
