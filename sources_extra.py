"""Extra job sources for Job_hunter: JobSpy, Adzuna, Jooble, Gmail alert emails.

Every collector returns job dicts in Job_hunter's shape (see make_job) and takes a
keep(job) -> bool filter so title excludes / minimum title score stay in one place.
"""
import email
import email.policy
import email.utils
import hashlib
import html
import imaplib
import json
import math
import os
import re
import time
from datetime import datetime, timedelta
from html.parser import HTMLParser

import requests

JOB_KEYS = ("id", "source", "title", "beruf", "employer", "city", "published", "url",
            "external_url", "description")

_ID_PATTERNS = (
    ("LI", r"linkedin\.com/(?:comm/)?jobs/view/(?:[^/?#]*?-)?(\d{6,})"),
    ("IN", r"indeed\.[a-z.]+/.*?[?&]jk=([0-9a-f]{8,})"),
    ("GD", r"glassdoor\.[a-z.]+/.*?[?&]jobListingId=(\d+)"),
    ("XI", r"xing\.com/jobs/[^?#]*?-(\d{5,})(?:[/?#]|$)"),
    ("SS", r"stepstone\.de/[^?#]*?-(\d{5,})(?:-inline)?\.html"),
)
SITE_LABELS = {"linkedin": "LinkedIn", "indeed": "Indeed", "glassdoor": "Glassdoor", "google": "Google Jobs"}


def job_id_from_url(url):
    """Stable cross-route id for known job sites, else None."""
    for prefix, pattern in _ID_PATTERNS:
        m = re.search(pattern, url or "", re.I)
        if m:
            return f"{prefix}:{m.group(1)}"
    return None


def blank(value):
    """'' for None/NaN/NaT, else the stripped string."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    text = str(value).strip()
    return "" if text in ("nan", "NaT", "None") else text


def make_job(**fields):
    job = {k: "" for k in JOB_KEYS}
    job.update({"queries": [], "remote": False})
    job.update(fields)
    for k in JOB_KEYS:
        job[k] = blank(job[k])
    job["remote"] = job["remote"] is True
    return job


def _date(value):
    text = blank(value)
    return text[:10] if re.match(r"\d{4}-\d{2}-\d{2}", text) else ""


def _jobspy_id(row):
    url = blank(row.get("job_url"))
    found = job_id_from_url(url)
    if found:
        return found
    site = blank(row.get("site")).lower()
    if site == "google" or not blank(row.get("id")):
        return "GJ:" + hashlib.sha1(url.encode()).hexdigest()[:16]
    return f"{site[:2].upper()}:{blank(row.get('id')).split('-', 1)[-1]}"


def collect_jobspy(cfg, queries, days, keep, log, msg_queue, stop_event, scrape=None):
    if scrape is None:
        from jobspy import scrape_jobs as scrape
    sites = cfg.get("sites", list(SITE_LABELS))
    delay = float(cfg.get("request_delay_seconds", 3))
    log(f"--- JobSpy ({', '.join(sites)}): {len(queries)} queries, last {days} days ---")
    jobs = {}
    for i, q in enumerate(queries, 1):
        if stop_event.is_set():
            break
        try:
            df = scrape(site_name=sites, search_term=q, google_search_term=f"{q} jobs in Germany",
                        location="Germany", country_indeed="Germany", hours_old=days * 24,
                        results_wanted=int(cfg.get("results_per_query", 25)),
                        linkedin_fetch_description=True, verbose=0)
        except Exception as exc:  # one blocked site/query must not stop the run
            log(f"  JobSpy '{q}': {exc.__class__.__name__}: {exc}")
            df = None
        for site, err in (getattr(df, "attrs", {}) or {}).get("errors", {}).items():
            log(f"  JobSpy '{q}' {site}: {err}")
        rows = df.to_dict("records") if df is not None else []
        kept = 0
        for row in rows:
            job_id = _jobspy_id(row)
            if job_id in jobs:
                if q not in jobs[job_id]["queries"]:
                    jobs[job_id]["queries"].append(q)
                continue
            job = make_job(
                id=job_id, source=SITE_LABELS.get(blank(row.get("site")).lower(), blank(row.get("site"))),
                title=row.get("title"), employer=row.get("company"), city=row.get("location"),
                published=_date(row.get("date_posted")), url=row.get("job_url"),
                external_url=row.get("job_url_direct"), description=row.get("description"),
                remote=row.get("is_remote") is True, queries=[q])
            if job["title"] and keep(job):
                jobs[job_id] = job
                kept += 1
        log(f"  [{i}/{len(queries)}] '{q}': {len(rows)} found, {kept} new relevant")
        msg_queue.put(("progress", (i, len(queries), f"JobSpy query {i}/{len(queries)}, {len(jobs)} relevant")))
        if i < len(queries):
            time.sleep(delay)
    return list(jobs.values())


def html_text(raw):
    """Plain text from a small HTML snippet."""
    text = re.sub(r"(?i)<br\s*/?>|</p>|</li>", "\n", raw or "")
    return re.sub(r"[ \t]+", " ", html.unescape(re.sub(r"<[^>]+>", "", text))).strip()


def load_secrets(folder, log):
    """profiles/<name>/secrets.json -> dict; {} when missing or unreadable (never raises)."""
    path = os.path.join(folder, "secrets.json")
    if not os.path.exists(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError) as exc:
        log(f"secrets.json unreadable ({exc.__class__.__name__}) — sources that need keys are skipped")
        return {}


def _section(secrets, name, log):
    """secrets[name] if it is a dict; anything else is a config mistake -> {} plus one log line."""
    value = secrets.get(name) if isinstance(secrets, dict) else None
    if value is None or isinstance(value, dict):
        return value or {}
    log(f'secrets.json: "{name}" must be an object like {{"key": "..."}} — {name} skipped')
    return {}


def _scrub(text, hide):
    for secret in hide:
        if secret:
            text = text.replace(str(secret), "***")
    return text


def _paged(name, cfg, queries, keep, log, msg_queue, stop_event, fetch_page, hide=()):
    """Shared query x page loop; fetch_page(q, page) -> list of job dicts (raises on HTTP trouble)."""
    pages = int(cfg.get("pages_per_query", 2))
    jobs = {}
    for i, q in enumerate(queries, 1):
        if stop_event.is_set():
            break
        for page in range(1, pages + 1):
            try:
                batch = fetch_page(q, page)
            except Exception as exc:  # one bad query must not stop the run
                log(_scrub(f"  {name} '{q}' p{page}: {exc.__class__.__name__}: {exc}", hide))
                break
            for job in batch:
                if job["id"] in jobs:
                    if q not in jobs[job["id"]]["queries"]:
                        jobs[job["id"]]["queries"].append(q)
                elif job["title"] and keep(job):
                    jobs[job["id"]] = job
            if not batch:
                break
        msg_queue.put(("progress", (i, len(queries), f"{name} query {i}/{len(queries)}, {len(jobs)} relevant")))
    log(f"  {name}: {len(jobs)} relevant jobs")
    return list(jobs.values())


def collect_adzuna(cfg, secrets, queries, days, keep, log, msg_queue, stop_event, get=requests.get):
    keys = _section(secrets, "adzuna", log)
    if not (keys.get("app_id") and keys.get("app_key")):
        log("--- Adzuna: no key in secrets.json, skipped ---")
        return []
    log(f"--- Adzuna: {len(queries)} queries, last {days} days ---")

    def fetch(q, page):
        resp = get(f"https://api.adzuna.com/v1/api/jobs/de/search/{page}", timeout=30,
                   params={"app_id": keys["app_id"], "app_key": keys["app_key"], "what": q,
                           "max_days_old": days, "results_per_page": 50, "content-type": "application/json"})
        if resp.status_code != 200:
            raise RuntimeError(f"HTTP {resp.status_code} {resp.text[:120]}")
        return [make_job(id=f"AZ:{r.get('id')}", source="Adzuna", title=html_text(r.get("title")),
                         employer=(r.get("company") or {}).get("display_name"),
                         city=(r.get("location") or {}).get("display_name"), published=_date(r.get("created")),
                         url=r.get("redirect_url"), description=html_text(r.get("description")), queries=[q])
                for r in resp.json().get("results") or [] if r.get("id")]
    return _paged("Adzuna", cfg, queries, keep, log, msg_queue, stop_event, fetch,
                  hide=(keys["app_id"], keys["app_key"]))


def collect_jooble(cfg, secrets, queries, days, keep, log, msg_queue, stop_event, post=requests.post):
    key = _section(secrets, "jooble", log).get("key")
    if not key:
        log("--- Jooble: no key in secrets.json, skipped ---")
        return []
    log(f"--- Jooble: {len(queries)} queries, last {days} days ---")
    cutoff = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d")

    def fetch(q, page):
        resp = post(f"https://jooble.org/api/{key}", timeout=30,
                    json={"keywords": q, "location": "Deutschland", "page": page})
        if resp.status_code != 200:
            raise RuntimeError(f"HTTP {resp.status_code}")
        out = []
        for r in resp.json().get("jobs") or []:
            published = _date(r.get("updated"))
            if r.get("id") is None or (published and published < cutoff):
                continue
            out.append(make_job(id=f"JB:{r.get('id')}", source="Jooble", title=html_text(r.get("title")),
                                employer=r.get("company"), city=r.get("location"), published=published,
                                url=r.get("link"), description=html_text(r.get("snippet")), queries=[q]))
        return out
    return _paged("Jooble", cfg, queries, keep, log, msg_queue, stop_event, fetch, hide=(key,))


# ---------------------------------------------------------------------------
# Gmail job-alert emails (read-only)
# ---------------------------------------------------------------------------
ALERT_SOURCES = {"linkedin.com": "LinkedIn", "indeed.com": "Indeed", "xing.com": "XING", "stepstone.de": "StepStone"}


class _Anchors(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.links, self._href, self._text = [], None, []

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            self._href, self._text = dict(attrs).get("href") or "", []

    def handle_data(self, data):
        if self._href is not None:
            self._text.append(data)

    def handle_endtag(self, tag):
        if tag == "a" and self._href is not None:
            self.links.append((self._href, " ".join("".join(self._text).split())))
            self._href = None


def parse_alert_html(html_text, sender_domain):
    """Jobs linked from one alert email; title = longest link text seen for that job id."""
    parser = _Anchors()
    parser.feed(html_text or "")
    source = next((v for k, v in ALERT_SOURCES.items() if sender_domain.endswith(k)), sender_domain)
    jobs = {}
    for href, text in parser.links:
        job_id = job_id_from_url(href)
        if not job_id:
            continue
        url = href.split("?")[0] if job_id.startswith("LI:") else href
        job = jobs.setdefault(job_id, make_job(id=job_id, source=source, url=url, queries=["email alert"]))
        if len(text) > len(job["title"]):
            job["title"] = text
    return [j for j in jobs.values() if j["title"]]


def _html_part(msg):
    for part in msg.walk():
        if part.get_content_type() == "text/html":
            raw = part.get_payload(decode=True) or b""
            try:
                return raw.decode(part.get_content_charset() or "utf-8", errors="replace")
            except LookupError:  # e.g. charset="unknown-8bit"
                return raw.decode("utf-8", errors="replace")
    return ""


def collect_email_alerts(cfg, secrets, days, keep, log, msg_queue, stop_event, imap_factory=imaplib.IMAP4_SSL):
    creds = _section(secrets, "gmail", log)
    if not (creds.get("address") and creds.get("app_password")):
        log("--- Email alerts: no Gmail address/app password in secrets.json, skipped ---")
        return []
    domains = tuple(cfg.get("sender_domains") or ALERT_SOURCES)
    since = (datetime.now() - timedelta(days=days)).strftime("%d-%b-%Y")
    log(f"--- Email alerts: {creds['address']} since {since} ---")
    jobs = {}
    imap = None
    try:
        imap = imap_factory("imap.gmail.com", timeout=30)  # a hung connection must not block the worker forever
        imap.login(creds["address"], creds["app_password"])
        imap.select("INBOX", readonly=True)  # never marks, moves or deletes mail
        _typ, data = imap.search(None, "SINCE", since)
        nums = (data[0] or b"").split()
        for i, num in enumerate(nums, 1):
            if stop_event.is_set():
                break
            try:
                _typ, parts = imap.fetch(num, "(BODY.PEEK[])")
                raw = next((p[1] for p in parts if isinstance(p, tuple)), b"")
                msg = email.message_from_bytes(raw, policy=email.policy.default)
                sender = email.utils.parseaddr(str(msg.get("From", "")))[1].lower()
                domain = sender.rsplit("@", 1)[-1]
                if not domain.endswith(domains):
                    continue
                for job in parse_alert_html(_html_part(msg), domain):
                    if job["id"] not in jobs and keep(job):
                        jobs[job["id"]] = job
            except Exception as exc:  # one odd message must not abort the others
                log(f"  Email {num!r} skipped: {exc.__class__.__name__}: {exc}")
            if i % 20 == 0 or i == len(nums):
                msg_queue.put(("progress", (i, len(nums), f"Email alerts {i}/{len(nums)}")))
    except Exception as exc:  # bad password / network: log and keep the rest of the run
        log(f"  Email alerts failed: {exc.__class__.__name__}: {exc}")
    finally:
        if imap is not None:
            try:
                imap.logout()
            except Exception:
                pass
    log(f"  Email alerts: {len(jobs)} relevant jobs")
    return list(jobs.values())
