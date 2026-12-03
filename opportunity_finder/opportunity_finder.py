#!/usr/bin/env python3
"""
Opportunity Finder - collects job vacancies, consultancies and firm tenders in
climate & environment, disaster risk & resilience, and water/agriculture/food
from many official public feeds and APIs, and saves them to one Excel file.

Built-in sources (official, machine-readable - no copying of web pages):
  1. ReliefWeb Jobs API       - thousands of UN, NGO and donor jobs/consultancies (free appname needed)
  2. UN Careers job feed      - UN Secretariat incl. UNEP, UN-Habitat, UNDRR, ESCAP, OCHA
  3. UNDP procurement RSS     - individual consultant calls and firm tenders, per country
  4. World Bank notices API   - consulting-services notices (firm EOIs, individual consultants)
  5. EU TED tenders API       - EU-funded service tenders (environment, forestry, studies)
  6. Organisation job boards  - any NGO/firm using Greenhouse, Lever, Workable, SmartRecruiters or Ashby
  7. Any RSS/Atom feed        - government vacancy pages (e.g. Bhutan RCSC), Google Alerts, blogs, etc.
  8. Job-alert emails         - reads alert emails in YOUR inbox from SEEK, Jora, Devex, UNGM, LinkedIn,
                                Impactpool etc. (sites whose terms forbid automated access to the website)

Usage:
  python opportunity_finder.py            # uses config.json (created on first run)
  python opportunity_finder.py --open     # also opens the Excel file when finished

Requires Python 3.8+. Optional: `pip install openpyxl` for Excel output (otherwise CSV).
"""
import argparse, csv, datetime as dt, email, html, imaplib, json, os, re, sys, urllib.error, urllib.parse, urllib.request
import email.utils
from email.header import decode_header, make_header
from html.parser import HTMLParser
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "config.json")
SEEN_PATH = os.path.join(HERE, "seen_ids.json")

DEFAULT_CONFIG = {
    # Fields of work - each with its own keywords. Add, remove or rename freely.
    "fields": {
        "Climate & environment": [
            "climate change", "climate adaptation", "adaptation", "mitigation", "NDC",
            "nationally determined contribution", "national adaptation plan", "carbon market", "Article 6",
            "greenhouse gas", "GHG inventory", "low carbon", "Green Climate Fund", "GCF",
            "biodiversity", "ecosystem", "conservation", "nature-based solutions", "natural resource management",
            "forestry", "forest", "REDD+", "environmental and social", "safeguards", "environment",
            "environmental",
        ],
        "Disaster risk & resilience": [
            "disaster risk", "DRR", "disaster management", "early warning", "resilience", "preparedness",
            "anticipatory action", "hydromet", "hydro-meteorological", "meteorological", "flood", "landslide",
            "GLOF", "glacial lake", "risk assessment", "vulnerability assessment", "emergency response",
        ],
        "Water, agriculture & food": [
            "water resources", "IWRM", "WASH", "water supply", "sanitation", "irrigation", "watershed",
            "climate-smart agriculture", "agriculture", "agricultural", "food security", "nutrition",
            "livestock", "rural development", "value chain", "fisheries",
        ],
    },
    # Home/focus countries and places - results here are labelled "Your countries".
    "countries": ["Bhutan", "Nepal", "India", "Bangladesh"],
    "home_places": ["Thimphu", "Paro", "Phuentsholing", "Kathmandu", "Dhaka", "New Delhi"],
    "include_international_and_remote": True,
    "keep_types": {"Consultancy": True, "Staff job": True, "Firm tender": True},

    "sources": {"reliefweb": True, "un_careers": True, "undp": True, "worldbank": True,
                "ted": True, "org_job_boards": True, "rss_feeds": True, "email_alerts": True},

    # 1. ReliefWeb: request a free appname at https://apidoc.reliefweb.int/#appname
    "reliefweb_appname": "PUT-YOUR-APPROVED-APPNAME-HERE",
    # 3. UNDP country feed codes (see https://procurement-notices.undp.org/proc_notices_rss_feed.cfm)
    "undp_country_codes": {"Bhutan": "BTN", "Nepal": "NEP", "India": "IND", "Bangladesh": "BGD"},
    # 4./5. How far back to look for newly published notices
    "worldbank_days_back": 45,
    "ted_days_back": 21,
    # 5. EU TED: service categories (CPV code prefixes) to search
    "ted_cpv_prefixes": ["907*", "7131*", "772*", "71241*", "79419*", "73*", "90711*"],

    # 6. Organisation job boards: add the board name from the organisation's careers link, e.g.
    #    job-boards.greenhouse.io/climatelead -> "climatelead";  jobs.lever.co/NAME;  apply.workable.com/NAME;
    #    jobs.smartrecruiters.com/NAME;  jobs.ashbyhq.com/NAME
    "org_job_boards": {
        "greenhouse": ["climatelead"],
        "lever": [],
        "workable": [],
        "smartrecruiters": [],
        "ashby": [],
    },

    # 7. Any RSS or Atom feed. mode: "keywords" = keep posts matching your fields;
    #    "vacancies" = keep any post that looks like a vacancy/tender (for generic government feeds);
    #    "all" = keep everything (for feeds that are already targeted, e.g. Google Alerts).
    #    Optional "country" labels where the feed's posts are based.
    #    Tip: create Google Alerts (google.com/alerts) such as "consultancy climate Bhutan",
    #    choose "Deliver to: RSS feed", and paste the feed link here with mode "all".
    "rss_feeds": [
        {"name": "Bhutan RCSC", "url": "https://rcsc.gov.bt/feed/", "country": "Bhutan", "mode": "vacancies"},
        {"name": "Bhutan MFA vacancies", "url": "https://www.mfa.gov.bt/tag/vacancy/feed/", "country": "Bhutan", "mode": "all"},
        {"name": "Bhutan Ministry of Finance", "url": "https://mof.gov.bt/feed/", "country": "Bhutan", "mode": "vacancies"},
        {"name": "Bhutan Ministry of Home Affairs", "url": "https://www.moha.gov.bt/feed/", "country": "Bhutan", "mode": "vacancies"},
    ],
    # 8. Job-alert emails. First create job alerts on SEEK, Jora, Devex, UNGM, LinkedIn etc. with your
    #    keywords, delivered to this mailbox. Gmail: turn on 2-step verification and create an
    #    "App password" (myaccount.google.com/apppasswords); Outlook: outlook.office365.com.
    #    The password can instead be put in an environment variable OPPFINDER_EMAIL_PASSWORD.
    #    mode: "all" keeps every job link found in the alerts; "keywords" keeps only those matching your fields.
    "email_alerts": {
        "imap_server": "imap.gmail.com",
        "email": "",
        "app_password": "",
        "folder": "INBOX",
        "days_back": 14,
        "mode": "all",
        "senders": {"seek": "SEEK", "jora": "Jora", "devex": "Devex", "ungm": "UNGM",
                    "linkedin": "LinkedIn", "impactpool": "Impactpool", "jobstreet": "Jobstreet",
                    "untalent": "UN Talent", "unjobs": "UNjobs", "idealist": "Idealist", "indeed": "Indeed"},
    },
    "output_folder": "",
}

UA = {"User-Agent": "Mozilla/5.0 (OpportunityFinder/2.0; personal job search)"}
TODAY = dt.date.today()
REMOTE_WORDS = ["home-based", "home based", "remote", "international consultant", "global"]
VACANCY_WORDS = re.compile(r"vacanc|recruit|hiring|\bjobs?\b|consult|expression of interest|\bEOI\b|tender|"
                           r"request for proposal|\bRFP\b|terms of reference|\bToR\b|position|internship|"
                           r"call for (applications|proposals)|selection of", re.I)
GOODS_WORKS = re.compile(r"^\s*(supply|procurement of|purchase|provision of goods|construction|rehabilitation works|"
                         r"civil works|delivery of|printing|vehicle|furniture|equipment)", re.I)
SERVICE_WORDS = re.compile(r"consult|services|study|assessment|evaluation|technical assistance|expert|specialist|"
                           r"advisor|adviser|firm|research|survey|design|training|plan", re.I)


# ================================================================ helpers
def http_get(url, data=None, timeout=45):
    headers = dict(UA)
    if data:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def get_json(url, body=None):
    return json.loads(http_get(url, json.dumps(body).encode() if body is not None else None))


def clean(text):
    text = html.unescape(re.sub(r"<[^>]+>", " ", html.unescape(str(text or ""))))
    return re.sub(r"\s+", " ", text).strip()


def pick(v):
    """Flatten multilingual dicts / lists returned by some APIs into one string."""
    if isinstance(v, dict):
        for k in ("eng", "ENG", "en", "EN"):
            if k in v:
                return pick(v[k])
        return pick(next(iter(v.values()))) if v else ""
    if isinstance(v, list):
        return ", ".join(pick(x) for x in v if x)
    return "" if v is None else str(v)


def parse_date(s):
    if not s:
        return None
    if isinstance(s, (int, float)):  # epoch milliseconds
        return dt.datetime.utcfromtimestamp(s / 1000).date()
    s = str(s).strip().replace("Z", "+00:00")
    fmts = ("%Y-%m-%dT%H:%M:%S%z", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d", "%Y%m%d", "%d-%b-%Y", "%d-%b-%y",
            "%a, %d %b %Y %H:%M:%S %z", "%a, %d %b %Y %H:%M:%S GMT", "%m/%d/%Y", "%d %B %Y")
    for cand in (s, s[:25], s[:19], s[:10]):
        for fmt in fmts:
            try:
                return dt.datetime.strptime(cand.strip(), fmt).date()
            except ValueError:
                continue
    m = re.search(r"(\d{4}-\d{2}-\d{2})", s)
    return dt.date.fromisoformat(m.group(1)) if m else None


def hits_in(text, keywords):
    out = []
    for k in keywords:
        flags = 0 if (k.isupper() and len(k) <= 5) else re.I  # NDC, DRR, WASH: exact case
        if re.search(r"(?<!\w)" + re.escape(k) + r"(?!\w)", text or "", flags):
            out.append(k)
    return out


def all_keywords(cfg):
    return [k for ks in cfg["fields"].values() for k in ks]


def classify_type(title, text, default):
    t = f"{title} {text}"
    if re.search(r"\b(EOI|expression of interest|request for proposals?|RFP|consulting firms?|firms?)\b", t, re.I) \
            and not re.search(r"individual consultant", t, re.I):
        return "Firm tender"
    if re.search(r"consult|\bIC\b|individual contract", t, re.I):
        return "Consultancy"
    return default


def record(cfg, source, title, org, country, kind, posted, closing, url, summary, scope=None):
    title, summary = clean(title), clean(summary)
    fields_hit, matches, score = [], [], 0
    for field, kws in cfg["fields"].items():
        t_hits = hits_in(title, kws)
        b_hits = [k for k in hits_in(summary, kws) if k not in t_hits]
        if t_hits or b_hits:
            fields_hit.append(field)
            matches += t_hits + b_hits
            score += 2 * len(t_hits) + len(b_hits)  # a match in the title counts double
    if scope is None:
        places = cfg["countries"] + cfg.get("home_places", [])
        where = f"{country} {title}"
        scope = "Your countries" if any(re.search(r"(?<!\w)" + re.escape(p) + r"(?!\w)", where, re.I)
                                        for p in places) else "International/remote"
    return {
        "Source": source, "Title": title, "Organisation": clean(org), "Country": clean(country),
        "Type": kind, "Scope": scope, "Field": ", ".join(fields_hit),
        "Posted": posted, "Closing date": closing,
        "Days left": (closing - TODAY).days if closing else None,
        "Relevance": score, "Keyword matches": ", ".join(dict.fromkeys(matches)),
        "Link": url, "Summary": summary[:400],
    }


def feed_items(xml_bytes):
    """Parse RSS 2.0, RSS 1.0 (RDF) or Atom into dicts with title/link/description/date."""
    root = ET.fromstring(xml_bytes)
    items = []
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if tag not in ("item", "entry"):
            continue
        d = {}
        for c in el:
            name = c.tag.split("}")[-1].lower()
            if name == "link" and c.get("href"):
                d.setdefault("link", c.get("href"))
            elif name in ("summary", "content") and "description" not in d:
                d["description"] = (c.text or "").strip()
            else:
                d.setdefault(name, (c.text or "").strip())
        d["date"] = d.get("date") or d.get("pubdate") or d.get("published") or d.get("updated")
        items.append(d)
    return items


# ================================================================ sources
def src_reliefweb(cfg):
    app = cfg["reliefweb_appname"]
    if not app or app.startswith("PUT-"):
        raise SkipSource("add your approved appname to config.json (free: https://apidoc.reliefweb.int/#appname)")
    kw_query = "(" + " OR ".join(f'"{k}"' for k in all_keywords(cfg)) + ")"
    open_cond = {"field": "date.closing", "value": {"from": TODAY.isoformat() + "T00:00:00+00:00"}}
    runs = []
    if cfg["countries"]:
        runs.append((kw_query, [open_cond, {"field": "country.name", "value": cfg["countries"], "operator": "OR"}]))
    if cfg.get("include_international_and_remote"):
        runs.append((kw_query + " AND (" + " OR ".join(f'"{w}"' for w in REMOTE_WORDS) + ")", [open_cond]))
    url = "https://api.reliefweb.int/v2/jobs?appname=" + urllib.parse.quote(app)
    out = []
    for query, conds in runs:
        for offset in range(0, 1000, 200):
            data = get_json(url, {
                "query": {"value": query, "fields": ["title", "body"]},
                "filter": {"operator": "AND", "conditions": conds},
                "fields": {"include": ["title", "url", "date.closing", "date.created", "source.name",
                                       "country.name", "type.name", "body"]},
                "sort": ["date.created:desc"], "limit": 200, "offset": offset})
            items = data.get("data", [])
            for item in items:
                f = item.get("fields", {})
                names = lambda key: ", ".join(x.get("name", "") for x in f.get(key, []) or [])
                rw_type = names("type")
                kind = classify_type(f.get("title", ""), rw_type, "Consultancy") if "consult" in rw_type.lower() \
                    else "Staff job"
                date = f.get("date") or {}
                out.append(record(cfg, "ReliefWeb", f.get("title"), names("source"),
                                  names("country") or "Remote/Global", kind,
                                  parse_date(date.get("created")), parse_date(date.get("closing")),
                                  f.get("url"), f.get("body", "")))
            if len(items) < 200:
                break
    return out


def src_un_careers(cfg):
    out = []
    for it in feed_items(http_get("https://careers.un.org/jobfeed")):
        desc = it.get("description", "")
        meta = {}
        for line in re.split(r"<br\s*/?>|\n", desc):
            if ":" in line:
                k, v = line.split(":", 1)
                meta[clean(k).lower()] = clean(v)
        closing = parse_date(meta.get("deadline"))
        if closing and closing < TODAY:
            continue
        level = meta.get("level", "")
        kind = "Consultancy" if level.upper().startswith(("CON", "IC")) else "Staff job"
        summary = f"{level} | {meta.get('job family', '')} | {meta.get('department/office', '')}"
        out.append(record(cfg, "UN Careers", it.get("title"), meta.get("department/office", "United Nations"),
                          meta.get("duty station", ""), kind, parse_date(meta.get("posted date")), closing,
                          it.get("link"), summary))
    return out


def src_undp(cfg):
    codes = cfg.get("undp_country_codes", {})
    feeds = [(c, f"https://procurement-notices.undp.org/rss_feeds/{codes[c]}.xml") for c in cfg["countries"] if c in codes]
    if cfg.get("include_international_and_remote") or not feeds:
        feeds.append(("", "https://procurement-notices.undp.org/rss_feeds/rss.xml"))
    out, errors = [], []
    for country, url in feeds:
        try:
            items = feed_items(http_get(url))
        except Exception as e:
            errors.append(f"{country or 'all countries'}: {e}")
            continue
        for it in items:
            title, desc = it.get("title", ""), it.get("description", "")
            if GOODS_WORKS.search(title) and not SERVICE_WORDS.search(title):
                continue  # skip goods and civil-works tenders
            m = re.search(r"[Dd]eadline\s*:?\s*([0-9]{1,2}[-/ ][A-Za-z]{3}[-/ ][0-9]{2,4}|\d{4}-\d{2}-\d{2})", clean(desc))
            closing = parse_date(m.group(1).replace(" ", "-").replace("/", "-")) if m else None
            if closing and closing < TODAY:
                continue
            ctry = country
            if not ctry:
                m2 = re.search(r"(?:Office|Country)\s*:?\s*(?:UNDP\s*)?([A-Z][A-Za-z .'-]+)", clean(desc))
                ctry = m2.group(1).strip() if m2 else ""
            out.append(record(cfg, "UNDP", title, "UNDP", ctry, classify_type(title, desc, "Firm tender"),
                              parse_date(it.get("date")), closing, it.get("link"), desc,
                              "Your countries" if country else None))
    if errors and not out:
        raise RuntimeError("; ".join(errors))
    return out


def src_worldbank(cfg):
    base = "https://datacatalogapi.worldbank.org/dexapps/fone/api/apiservice"
    out, skip = [], 0
    since = TODAY - dt.timedelta(days=cfg.get("worldbank_days_back", 45))
    wanted = {c.lower() for c in cfg["countries"]}
    for _ in range(10):
        data = get_json(base + "?" + urllib.parse.urlencode(
            {"datasetId": "DS00979", "resourceId": "RS00909", "top": 1000, "skip": skip, "type": "json"}))
        rows = data.get("data") if isinstance(data, dict) else data
        if isinstance(rows, dict):
            rows = rows.get("data") or rows.get("items") or []
        if not rows:
            break
        old = 0
        for r in rows:
            pub = parse_date(r.get("publication_date"))
            if pub and pub < since:
                old += 1
                continue
            if "consult" not in f"{r.get('procurement_category') or ''} {r.get('notice_type') or ''}".lower():
                continue
            ctry = r.get("country_name") or ""
            if ctry.lower() not in wanted and not cfg.get("include_international_and_remote"):
                continue
            closing = parse_date(r.get("deadline_date"))
            if closing and closing < TODAY:
                continue
            method = r.get("procurement_method") or ""
            out.append(record(cfg, "World Bank", r.get("bid_description") or r.get("project_id"),
                              f"World Bank project {r.get('project_id', '')}", ctry,
                              "Consultancy" if re.search("individual", method, re.I) else "Firm tender",
                              pub, closing, r.get("url"),
                              f"{r.get('sector', '')} | {r.get('notice_type', '')} | {method}"))
        if old == len(rows) or len(rows) < 1000:
            break
        skip += 1000
    return out


def src_ted(cfg):
    since = TODAY - dt.timedelta(days=cfg.get("ted_days_back", 21))
    query = (f"publication-date>={since:%Y%m%d} AND notice-type IN (cn-standard pin-cfc-standard) "
             f"AND classification-cpv IN ({' '.join(cfg['ted_cpv_prefixes'])})")
    fields = ["publication-number", "notice-title", "buyer-name", "buyer-country", "publication-date",
              "deadline-receipt-tender-date-lot"]
    url = "https://api.ted.europa.eu/v3/notices/search"
    body = {"query": query, "fields": fields, "limit": 250, "scope": "ACTIVE",
            "onlyLatestVersions": True, "paginationMode": "ITERATION"}
    out = []
    for _ in range(12):
        try:
            data = get_json(url, body)
        except urllib.error.HTTPError as e:
            if e.code == 400 and "deadline-receipt-tender-date-lot" in body["fields"]:
                body["fields"] = fields[:-1]  # retry without the deadline field
                continue
            raise
        for n in data.get("notices", []):
            pubno = n.get("publication-number", "")
            out.append(record(cfg, "EU TED", pick(n.get("notice-title")), pick(n.get("buyer-name")),
                              pick(n.get("buyer-country")), "Firm tender",
                              parse_date(pick(n.get("publication-date"))),
                              parse_date(pick(n.get("deadline-receipt-tender-date-lot")).split(",")[0]),
                              f"https://ted.europa.eu/en/notice/-/detail/{pubno}", pick(n.get("buyer-name"))))
        token = data.get("iterationNextToken")
        if not token or not data.get("notices"):
            break
        body["iterationNextToken"] = token
    return [r for r in out if not (r["Closing date"] and r["Closing date"] < TODAY)]


def src_org_job_boards(cfg):
    boards = cfg.get("org_job_boards", {})
    out, errors = [], []

    def add(org, title, loc, posted, url, text, remote=False):
        kind = classify_type(title, "", "Staff job") if re.search(r"consult", title, re.I) else "Staff job"
        out.append(record(cfg, "Org job board", title, org, loc + (" (remote)" if remote else ""),
                          kind, parse_date(posted), None, url, text))

    for name in boards.get("greenhouse", []):
        try:
            for j in get_json(f"https://boards-api.greenhouse.io/v1/boards/{name}/jobs?content=true").get("jobs", []):
                add(name, j.get("title"), (j.get("location") or {}).get("name", ""), j.get("updated_at"),
                    j.get("absolute_url"), j.get("content", ""))
        except Exception as e:
            errors.append(f"greenhouse/{name}: {e}")
    for name in boards.get("lever", []):
        try:
            for j in get_json(f"https://api.lever.co/v0/postings/{name}?mode=json"):
                cat = j.get("categories") or {}
                add(name, j.get("text"), cat.get("location", ""), j.get("createdAt"), j.get("hostedUrl"),
                    j.get("descriptionPlain", ""), "remote" in (j.get("workplaceType") or "").lower())
        except Exception as e:
            errors.append(f"lever/{name}: {e}")
    for name in boards.get("workable", []):
        try:
            for j in get_json(f"https://apply.workable.com/api/v1/widget/accounts/{name}").get("jobs", []):
                add(name, j.get("title"), ", ".join(x for x in (j.get("city"), j.get("country")) if x),
                    j.get("published_on") or j.get("created_at"), j.get("url") or j.get("application_url"),
                    "", bool(j.get("telecommuting")))
        except Exception as e:
            errors.append(f"workable/{name}: {e}")
    for name in boards.get("smartrecruiters", []):
        try:
            for j in get_json(f"https://api.smartrecruiters.com/v1/companies/{name}/postings?limit=100").get("content", []):
                loc = j.get("location") or {}
                add(name, j.get("name"), ", ".join(x for x in (loc.get("city"), loc.get("country")) if x),
                    j.get("releasedDate"), f"https://jobs.smartrecruiters.com/{name}/{j.get('id')}", "",
                    bool(loc.get("remote")))
        except Exception as e:
            errors.append(f"smartrecruiters/{name}: {e}")
    for name in boards.get("ashby", []):
        try:
            for j in get_json(f"https://api.ashbyhq.com/posting-api/job-board/{name}").get("jobs", []):
                add(name, j.get("title"), j.get("location", ""), j.get("publishedAt"), j.get("jobUrl"),
                    j.get("descriptionPlain", ""), bool(j.get("isRemote")))
        except Exception as e:
            errors.append(f"ashby/{name}: {e}")
    if not any(boards.get(k) for k in boards):
        raise SkipSource("no organisation boards listed in config.json")
    if errors:
        cfg["_warnings"].append("some boards failed: " + "; ".join(errors))
    return out


def src_rss_feeds(cfg):
    feeds = cfg.get("rss_feeds", [])
    if not feeds:
        raise SkipSource("no feeds listed in config.json")
    out, errors = [], []
    for f in feeds:
        try:
            items = feed_items(http_get(f["url"]))
        except Exception as e:
            errors.append(f"{f.get('name', f['url'])}: {e}")
            continue
        mode = f.get("mode", "keywords")
        for it in items:
            title, desc = it.get("title", ""), it.get("description", "")
            posted = parse_date(it.get("date"))
            if mode == "vacancies" and not VACANCY_WORDS.search(f"{title} {clean(desc)[:300]}"):
                continue
            if posted and (TODAY - posted).days > 60:
                continue  # ignore old posts
            r = record(cfg, f.get("name", "RSS"), title, f.get("name", ""), f.get("country", ""),
                       classify_type(title, desc, "Staff job"), posted, None, it.get("link"), desc)
            if mode in ("all", "vacancies") and r["Relevance"] == 0:
                r["Field"], r["Relevance"] = "Check manually", 0.5
            out.append(r)
    if errors:
        cfg["_warnings"].append("some feeds failed: " + "; ".join(errors))
        if not out and len(errors) == len(feeds):
            raise RuntimeError("; ".join(errors))
    return out


class SkipSource(Exception):
    pass


class _Links(HTMLParser):
    def __init__(self):
        super().__init__()
        self.links, self._href, self._text = [], None, []

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            self._href, self._text = dict(attrs).get("href"), []

    def handle_data(self, data):
        if self._href is not None:
            self._text.append(data)

    def handle_endtag(self, tag):
        if tag == "a" and self._href:
            self.links.append((self._href, clean(" ".join(self._text))))
            self._href = None


NOT_A_JOB = re.compile(
    r"unsubscribe|privacy|terms (and|&) conditions|terms of (use|service)|view (in|this|all|more|online)|"
    r"see (all|more)|in your browser|manage (your|alerts|subscriptions|email|preferences)|preferences|"
    r"help cent|customer support|support cent|contact us|download|app store|google play|^log ?in|^sign ?in|"
    r"^apply( now)?$|^search\b|new search|search jobs|more jobs|similar jobs|^save\b|save (this|job|search)|"
    r"job alert|create alert|feedback|facebook|twitter|instagram|youtube|^https?://|^\W*$", re.I)


def src_email_alerts(cfg):
    ec = cfg.get("email_alerts") or {}
    password = os.environ.get("OPPFINDER_EMAIL_PASSWORD") or ec.get("app_password")
    if not ec.get("email") or not password:
        raise SkipSource("add your email and app password under email_alerts in config.json")
    since = (TODAY - dt.timedelta(days=ec.get("days_back", 14))).strftime("%d-%b-%Y")
    box = imaplib.IMAP4_SSL(ec.get("imap_server", "imap.gmail.com"))
    out = []
    try:
        box.login(ec["email"], password)
        box.select(ec.get("folder", "INBOX"), readonly=True)  # read-only: nothing is marked or changed
        for key, label in ec.get("senders", {}).items():
            typ, data = box.search(None, "SINCE", since, "FROM", f'"{key}"')
            ids = data[0].split() if typ == "OK" and data and data[0] else []
            for mid in ids[-60:]:  # most recent 60 alert emails per sender
                typ, msg_data = box.fetch(mid, "(BODY.PEEK[])")
                if typ != "OK":
                    continue
                msg = email.message_from_bytes(msg_data[0][1])
                subject = str(make_header(decode_header(msg.get("Subject", ""))))
                try:
                    posted = email.utils.parsedate_to_datetime(msg.get("Date")).date()
                except Exception:
                    posted = None
                html_part = None
                for part in msg.walk():
                    if part.get_content_type() == "text/html":
                        html_part = part.get_payload(decode=True).decode(part.get_content_charset() or "utf-8", "replace")
                        break
                if not html_part:
                    continue
                parser = _Links()
                parser.feed(html_part)
                for href, text in parser.links:
                    if len(text) < 12 or len(text) > 160 or NOT_A_JOB.search(text) or not re.search(r"[A-Za-z]{3}", text):
                        continue
                    r = record(cfg, f"{label} (email alert)", text, label, "",
                               classify_type(text, "", "Staff job"), posted, None, href, subject)
                    if ec.get("mode", "all") == "all" and r["Relevance"] == 0:
                        r["Field"], r["Relevance"] = "From your alert", 0.5
                    out.append(r)
    finally:
        try:
            box.logout()
        except Exception:
            pass
    return out


SOURCES = {
    "reliefweb": ("ReliefWeb", src_reliefweb),
    "un_careers": ("UN Careers", src_un_careers),
    "undp": ("UNDP", src_undp),
    "worldbank": ("World Bank", src_worldbank),
    "ted": ("EU TED", src_ted),
    "org_job_boards": ("Organisation job boards", src_org_job_boards),
    "rss_feeds": ("RSS/Atom feeds", src_rss_feeds),
    "email_alerts": ("Job-alert emails", src_email_alerts),
}

# ================================================================ output
COLUMNS = ["New", "Source", "Title", "Organisation", "Country", "Scope", "Type", "Field", "Posted",
           "Closing date", "Days left", "Relevance", "Keyword matches", "Link", "Summary"]
WIDTHS = [7, 13, 55, 24, 16, 15, 13, 26, 12, 12, 9, 10, 30, 8, 70]


def _style_header(ws, Font, PatternFill, Alignment):
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="18725D")
        c.alignment = Alignment(wrap_text=True, vertical="center")


def _write_sheet(ws, rows, st):
    Font, PatternFill, Alignment = st
    from openpyxl.utils import get_column_letter
    ws.append(COLUMNS)
    _style_header(ws, *st)
    new_fill = PatternFill("solid", fgColor="FFF4CC")
    for r in rows:
        ws.append([r.get(k) for k in COLUMNS])
        row = ws.max_row
        for c in ws[row]:
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        link = ws.cell(row, COLUMNS.index("Link") + 1)
        if link.value:
            link.hyperlink = link.value
            link.value = "Open"
            link.font = Font(name="Arial", size=10, color="0563C1", underline="single")
        for col in ("Posted", "Closing date"):
            ws.cell(row, COLUMNS.index(col) + 1).number_format = "yyyy-mm-dd"
        if r.get("New") == "NEW":
            for c in ws[row]:
                c.fill = new_fill
    for i, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = ws.dimensions


def save(rows, status, folder):
    os.makedirs(folder, exist_ok=True)
    stamp = TODAY.isoformat()
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        path = os.path.join(folder, f"opportunities_{stamp}.csv")
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=COLUMNS)
            w.writeheader()
            w.writerows(rows)
        return path
    st = (Font, PatternFill, Alignment)
    path = os.path.join(folder, f"opportunities_{stamp}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "All"
    _write_sheet(ws, rows, st)
    for kind, tab in (("Consultancy", "Consultancies"), ("Staff job", "Staff jobs"), ("Firm tender", "Firm tenders")):
        sub = [r for r in rows if r["Type"] == kind]
        if sub:
            _write_sheet(wb.create_sheet(tab), sub, st)
    ss = wb.create_sheet("Sources")
    ss.append(["Source", "Status", "Notices checked", "Kept in this file", "Note"])
    _style_header(ss, *st)
    for name, s in status.items():
        kept = sum(r["Source"] in s.get("labels", ()) for r in rows) if s["status"] == "OK" else None
        ss.append([name, s["status"], s.get("checked"), kept, s.get("note", "")])
        for c in ss[ss.max_row]:
            c.font = Font(name="Arial", size=10, color="C00000" if s["status"] == "Failed" else "000000")
    for col, w in zip("ABCDE", (24, 10, 16, 16, 90)):
        ss.column_dimensions[col].width = w
    wb.save(path)
    return path


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--open", action="store_true", help="open the result file when done")
    args = ap.parse_args()

    if not os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "w", encoding="utf-8") as fh:
            json.dump(DEFAULT_CONFIG, fh, indent=2)
        print(f"Created {CONFIG_PATH} - edit fields, countries, sources and your ReliefWeb appname there.")
    with open(CONFIG_PATH, encoding="utf-8") as fh:
        cfg = dict(DEFAULT_CONFIG, **json.load(fh))
    cfg["sources"] = dict(DEFAULT_CONFIG["sources"], **cfg.get("sources", {}))

    rows, status = [], {}
    label_of = {"Organisation job boards": {"Org job board"},
                "RSS/Atom feeds": {f.get("name", "RSS") for f in cfg.get("rss_feeds", [])},
                "Job-alert emails": {f"{v} (email alert)" for v in (cfg.get("email_alerts") or {}).get("senders", {}).values()}}
    for key, (name, fn) in SOURCES.items():
        if not cfg["sources"].get(key):
            status[name] = {"status": "Off", "note": "turned off in config.json"}
            continue
        print(f"Fetching {name} ...")
        cfg["_warnings"] = []
        try:
            got = fn(cfg)
            rows += got
            note = " ".join(cfg["_warnings"])
            status[name] = {"status": "OK", "checked": len(got), "labels": label_of.get(name, {name}), "note": note}
            print(f"  {len(got)} notices checked" + (f" ({note})" if note else ""))
        except SkipSource as e:
            status[name] = {"status": "Skipped", "note": str(e)}
            print(f"  skipped: {e}")
        except Exception as e:
            status[name] = {"status": "Failed", "note": f"{type(e).__name__}: {e}"}
            print(f"  ! failed: {e}")

    seen = set()
    if os.path.exists(SEEN_PATH):
        with open(SEEN_PATH, encoding="utf-8") as fh:
            seen = set(json.load(fh))
    keep_types = {k for k, v in cfg.get("keep_types", {}).items() if v}
    uniq, keys = [], set()
    for r in rows:
        k = r["Link"] or r["Title"]
        alt = re.sub(r"\W+", " ", r["Title"].lower()).strip() + f"|{r['Closing date']}"
        if k in keys or (r["Closing date"] and alt in keys):
            continue  # duplicate (same link, or same title and deadline from another source)
        if r["Relevance"] == 0 or r["Type"] not in keep_types:
            continue
        if r["Scope"] != "Your countries" and not cfg.get("include_international_and_remote"):
            continue
        keys.update({k, alt})
        r["New"] = "" if k in seen else "NEW"
        uniq.append(r)
    uniq.sort(key=lambda r: (r["New"] != "NEW", r["Scope"] != "Your countries", -r["Relevance"],
                             r["Days left"] if r["Days left"] is not None else 9999))
    with open(SEEN_PATH, "w", encoding="utf-8") as fh:
        json.dump(sorted(seen | {r["Link"] or r["Title"] for r in uniq}), fh)

    path = save(uniq, status, cfg.get("output_folder") or os.path.join(HERE, "results"))
    n_new = sum(r["New"] == "NEW" for r in uniq)
    by_type = {t: sum(r["Type"] == t for r in uniq) for t in ("Consultancy", "Staff job", "Firm tender")}
    print(f"\nDone: {len(uniq)} opportunities ({n_new} new) - " +
          ", ".join(f"{v} {k.lower()}" for k, v in by_type.items()) + f"\n-> {path}")
    failed = [n for n, s in status.items() if s["status"] == "Failed"]
    if failed:
        print("Sources that failed this time: " + ", ".join(failed) + " (see the 'Sources' tab)")
    if args.open:
        if sys.platform.startswith("win"):
            os.startfile(path)
        else:
            os.system(f'{"open" if sys.platform == "darwin" else "xdg-open"} "{path}"')


if __name__ == "__main__":
    main()
