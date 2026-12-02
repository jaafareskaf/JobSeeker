"""
Job Hunter — Germany (Step 3)

Searches the Bundesagentur für Arbeit (BA) job board, the Arbeitnow feed and your own list of
company career boards (Greenhouse, Lever, Ashby, Personio, Recruitee, SmartRecruiters) for two tracks:
  Track A  – qualified jobs (§18b / Blue Card / §19c routes)
  Track B  – Ausbildung (vocational training, §16a)

You can keep several profiles. Each profile is a folder  profiles/<name>/  holding
its own scoring rules (profile.json) and its own results database (jobs.db), so
profiles never mix their jobs or statuses. The company list is shared by all profiles.

Every result is scored with transparent, editable rules (profile.json)
and shown with the reasons behind its score.

Results are stored in the profile's jobs.db (SQLite) with an application status per job,
so each run shows what is new and keeps what you already triaged.

Track B also has an "Ausbildung portals" launcher that opens prefilled searches
for the major Ausbildung portals in your browser (they have no public APIs).

Requirements: Python 3.11+, `pip install requests openpyxl`  (openpyxl only for Excel export)
"""

import base64
import difflib
import html
import json
import os
import queue
import re
import shutil
import sqlite3
import sys
import threading
import time
import urllib.parse
import webbrowser
from datetime import datetime

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import requests

import sources_extra

APP_TITLE = "Job Hunter — Germany"

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROFILES_DIR = os.path.join(BASE_DIR, "profiles")
COMPANIES_PATH = os.path.join(BASE_DIR, "job_hunter_companies.json")
DEFAULT_PROFILE_NAME = "default"
# Single-profile files from the earlier version. On first start they are COPIED into
# profiles/default/ (originals are left untouched as a backup).
LEGACY_PROFILE_PATH = os.path.join(BASE_DIR, "job_hunter_profile.json")
LEGACY_DB_PATH = os.path.join(BASE_DIR, "job_hunter.db")

# ---------------------------------------------------------------------------
# Default profile (written to profiles/<name>/profile.json for new profiles)
# All patterns are case-insensitive regular expressions.
# ---------------------------------------------------------------------------
DEFAULT_PROFILE = {
    "profile_version": 1,
    "ba": {
        "enabled": True,
        "page_size": 50,
        "pages_per_query": 2,
        "published_within_days": 30,
        "request_delay_seconds": 0.4,
        "max_detail_fetches": 200,
        "include_temp_agencies": True,
        "include_private_recruiters": True,
    },
    "arbeitnow": {
        "enabled": True,
        "max_pages": 10,
        "request_delay_seconds": 0.5,
    },
    "jobspy": {
        "enabled": True,
        "sites": ["linkedin", "indeed"],  # glassdoor: 403 without proxy; google: no data (2026-12)
        "results_per_query": 25,
        "request_delay_seconds": 3,
        # Per track: "jobspy_queries": [...] inside track_a/track_b overrides that track's queries for JobSpy.
    },
    # Adzuna / Jooble need free API keys in profiles/<name>/secrets.json; without them they are skipped.
    "adzuna": {"enabled": True, "pages_per_query": 2},
    "jooble": {"enabled": True, "pages_per_query": 2},
    # Reads job-alert emails (read-only) from the Gmail in secrets.json: {"gmail": {"address", "app_password"}}.
    "email_alerts": {"enabled": True, "sender_domains": ["linkedin.com", "indeed.com", "xing.com", "stepstone.de"]},
    "companies": {
        "enabled": True,
        "request_delay_seconds": 0.5,
        "location_regex": r"germany|deutschland|\bde\b|berlin|m[uü]nchen|munich|hamburg|k[oö]ln|cologne|"
                          r"frankfurt|stuttgart|d[uü]sseldorf|leipzig|dresden|hannover|n[uü]rnberg|nuremberg|"
                          r"bremen|essen|dortmund|bonn|karlsruhe|mannheim|potsdam|heidelberg|freiburg|"
                          r"aachen|m[uü]nster|remote|europe|emea|\beu\b",
    },
    "track_a": {
        "label": "Track A – Jobs",
        "angebotsart": 1,
        "queries": [
            "Localization", "Lokalisierung", "Localization Engineer",
            "Übersetzungsmanagement", "Sprachtechnologie", "Computerlinguistik",
            "NLP", "Natural Language Processing", "Speech Recognition",
            "Machine Learning Engineer", "AI Engineer", "KI Engineer",
            "Data Analyst", "Datenanalyst", "Data Engineer",
            "Python Developer", "Python Entwickler",
            "Automation Engineer", "Prozessautomatisierung",
            "Prompt Engineer", "Arabisch", "Arabic",
        ],
        "title_rules": [
            {"label": "Core localization / language-tech title", "weight": 30, "patterns": [
                r"locali[sz]ation", r"lokalisierung", r"language data", r"sprachdaten",
                r"computerlinguist", r"\bnlp\b", r"natural language", r"\bspeech\b",
                r"spracherkennung", r"\basr\b", r"linguist", r"sprachtechnolog",
                r"translation (technology|engineer|management|operations)",
                r"übersetzungsmanagement",
            ]},
            {"label": "AI / data / automation title", "weight": 15, "patterns": [
                r"machine learning", r"\bml\b", r"\bai\b", r"\bki\b",
                r"artificial intelligence", r"künstliche intelligenz",
                r"data analyst", r"datenanalyst", r"data engineer", r"data scien",
                r"python", r"automati[sz]", r"automatisierung", r"workflow",
                r"prompt", r"\bllm\b", r"generative ai", r"\bgenai\b",
            ]},
            {"label": "Arabic in title", "weight": 10, "patterns": [r"arab"]},
        ],
        "title_score_cap": 45,
        "description_bonus": {
            "weight": 5,
            "cap": 30,
            "patterns": [
                r"arab", r"\bllm", r"gemini", r"openai|\bgpt", r"\bocr\b",
                r"machine translation|maschinelle übersetzung",
                r"\btms\b|translation management",
                r"quality assurance|qualitätssicherung",
                r"pipeline", r"\bnlp\b", r"whisper|\basr\b|speech",
                r"python", r"subtit|untertitel", r"dubbing|synchronisation",
            ],
        },
        "flags": [
            {"label": "Visa / relocation support mentioned", "weight": 10,
             "pattern": r"visa sponsor|visa support|visum|relocation|umzugs|blue card|blaue karte"},
        ],
        "english_posting_weight": 5,
        "penalties": [
            {"label": "German C1/C2 required", "weight": -20,
             "pattern": r"(deutsch|german)[^.\n]{0,40}\b(c1|c2)\b|\b(c1|c2)\b[^.\n]{0,25}(deutsch|german)"},
            {"label": "Fluent / business-fluent German", "weight": -15,
             "pattern": r"verhandlungssicher[^.\n]{0,30}deutsch|deutsch[^.\n]{0,30}verhandlungssicher|"
                        r"business[- ]fluent german|fluent (in )?german|fließend[^.\n]{0,15}deutsch|"
                        r"fliessend[^.\n]{0,15}deutsch|deutsch[^.\n]{0,15}fließend"},
            {"label": "Native German required", "weight": -40,
             "pattern": r"muttersprach[^.\n]{0,30}deutsch|deutsch[^.\n]{0,20}muttersprach|"
                        r"native german|german native|deutsche muttersprache"},
            {"label": "8+ years experience asked", "weight": -15,
             "pattern": r"\b(8|9|10|12|15)\+?\s*(jahre|years)"},
        ],
        "title_excludes": [
            r"werkstudent", r"working student", r"praktik", r"\bintern\b", r"internship",
            r"minijob", r"aushilfe", r"ehrenamt", r"volunteer", r"abschlussarbeit",
            r"thesis", r"nebenjob", r"ausbildung zu[mr]", r"duales studium", r"\bazubi",
        ],
        "salary": {
            "mode": "annual",
            "thresholds": [
                {"min": 50700, "label": "≥ €50,700 (Blue Card)", "weight": 10},
                {"min": 45934, "label": "≥ €45,934 (Blue Card shortage)", "weight": 8},
                {"min": 45630, "label": "≥ €45,630 (§19c IT)", "weight": 6},
            ],
            "below_label": "< €45,630 (§18b only)",
            "below_weight": 0,
        },
        "min_title_score_for_details": 10,
    },
    "track_b": {
        "label": "Track B – Ausbildung",
        "angebotsart": 4,
        "queries": [
            "Fachinformatiker Daten- und Prozessanalyse",
            "Fachinformatiker Anwendungsentwicklung",
            "Kaufmann für Digitalisierungsmanagement",
            "Kauffrau für Digitalisierungsmanagement",
            "Mathematisch-technischer Softwareentwickler",
        ],
        "title_rules": [
            {"label": "Daten- und Prozessanalyse", "weight": 30, "patterns": [
                r"daten- und prozessanalyse", r"datenanalyse", r"prozessanalyse"]},
            {"label": "Other target profession", "weight": 20, "patterns": [
                r"anwendungsentwicklung", r"digitalisierungsmanagement",
                r"mathematisch-technische"]},
            {"label": "Fachinformatiker (any)", "weight": 5, "patterns": [r"fachinformatiker"]},
        ],
        "title_score_cap": 40,
        "description_bonus": {
            "weight": 5,
            "cap": 20,
            "patterns": [
                r"tarif", r"python", r"\bsql\b", r"künstliche intelligenz|\bki\b|\bai\b",
                r"verkürz", r"international", r"englisch|english",
            ],
        },
        "flags": [],
        "english_posting_weight": 0,
        "penalties": [],
        "title_excludes": [r"umschulung", r"schulische ausbildung"],
        "feed_title_require": r"ausbildung|azubi|auszubildende",
        "salary": {
            "mode": "monthly",
            "thresholds": [
                {"min": 1048, "label": "pay ≥ €1,048/month (visa OK)", "weight": 10},
            ],
            "below_label": "pay < €1,048/month (visa needs extra funds)",
            "below_weight": -25,
        },
        "min_title_score_for_details": 5,
        "portals": [
            {"name": "Ausbildung.de", "domain": "ausbildung.de"},
            {"name": "AZUBIYO", "domain": "azubiyo.de"},
            {"name": "Azubi.de", "domain": "azubi.de"},
            {"name": "AUBI-plus", "domain": "aubi-plus.de"},
            {"name": "IHK-Lehrstellenbörse", "domain": "ihk-lehrstellenboerse.de"},
            {"name": "IHK Ausbildungsatlas", "domain": "derausbildungsatlas.de"},
            {"name": "Lehrstellen-Radar (Handwerk)", "domain": "lehrstellen-radar.de"},
            {"name": "ausbildungsstellen.de", "domain": "ausbildungsstellen.de"},
            {"name": "Ausbildungsheld", "domain": "ausbildungsheld.de"},
            {"name": "ausbildung123", "domain": "ausbildung123.de"},
            {"name": "Jumpforward", "domain": "jumpforward.de"},
            {"name": "meinestadt.de", "domain": "meinestadt.de"},
            {"name": "StepStone", "domain": "stepstone.de"},
            {"name": "Indeed", "domain": "de.indeed.com"},
        ],
    },
}

TRACKS = ("track_a", "track_b")


def merge_defaults(user, default):
    """Fill keys missing from the user's profile with defaults (recursively for dicts)."""
    if not isinstance(user, dict) or not isinstance(default, dict):
        return user
    for key, value in default.items():
        if key not in user:
            user[key] = value
        elif isinstance(value, dict):
            merge_defaults(user[key], value)
    return user


def _write_default_profile(path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(DEFAULT_PROFILE, f, ensure_ascii=False, indent=2)


def load_profile(path):
    if not os.path.exists(path):
        _write_default_profile(path)
        return json.loads(json.dumps(DEFAULT_PROFILE))
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return merge_defaults(data, json.loads(json.dumps(DEFAULT_PROFILE)))


# ---------------------------------------------------------------------------
# Profiles: one folder per profile  ->  profiles/<name>/profile.json + jobs.db
# ---------------------------------------------------------------------------
PROFILE_NAME_RX = re.compile(r"[\w\- ]{1,40}")


def profile_paths(name):
    """Return (profile.json path, jobs.db path) for a profile name."""
    folder = os.path.join(PROFILES_DIR, name)
    return os.path.join(folder, "profile.json"), os.path.join(folder, "jobs.db")


def list_profiles():
    if not os.path.isdir(PROFILES_DIR):
        return []
    return sorted((n for n in os.listdir(PROFILES_DIR) if os.path.isfile(profile_paths(n)[0])),
                  key=str.lower)


def create_profile(name, copy_from=None):
    """Create profiles/<name>/profile.json. copy_from = existing profile name whose rules are copied,
    or None for the built-in defaults. The jobs.db is created empty when the profile is first opened."""
    name = (name or "").strip()
    if not PROFILE_NAME_RX.fullmatch(name):
        raise ValueError("Use 1–40 characters: letters, digits, spaces, '-' or '_'.")
    folder = os.path.join(PROFILES_DIR, name)
    if os.path.exists(folder) or any(n.lower() == name.lower() for n in list_profiles()):
        raise ValueError(f"A profile called '{name}' already exists.")
    os.makedirs(folder)
    prof_path, _db_path = profile_paths(name)
    if copy_from:
        shutil.copy2(profile_paths(copy_from)[0], prof_path)
    else:
        _write_default_profile(prof_path)
    return name


def ensure_profiles():
    """Guarantee at least one profile. The first time, copy the old single-profile files into 'default'."""
    os.makedirs(PROFILES_DIR, exist_ok=True)
    existing = list_profiles()
    if existing:
        return existing
    prof_path, db_path = profile_paths(DEFAULT_PROFILE_NAME)
    os.makedirs(os.path.dirname(prof_path), exist_ok=True)
    if os.path.exists(LEGACY_PROFILE_PATH):
        shutil.copy2(LEGACY_PROFILE_PATH, prof_path)
    else:
        _write_default_profile(prof_path)
    if os.path.exists(LEGACY_DB_PATH) and not os.path.exists(db_path):
        src = sqlite3.connect(LEGACY_DB_PATH)
        dst = sqlite3.connect(db_path)
        try:
            src.backup(dst)  # consistent copy, includes anything still in the -wal file
        finally:
            dst.close()
            src.close()
    return [DEFAULT_PROFILE_NAME]


# ---------------------------------------------------------------------------
# Bundesagentur für Arbeit client
# ---------------------------------------------------------------------------
class BAClient:
    BASE = "https://rest.arbeitsagentur.de/jobboerse/jobsuche-service"
    SEARCH_PATHS = ("/pc/v4/app/jobs", "/pc/v6/jobs", "/pc/v4/jobs")
    DETAIL_PATHS = ("/pc/v4/jobdetails/{}", "/pc/v3/jobdetails/{}")

    def __init__(self, log, stop_event, delay=0.4):
        self.log = log
        self.stop_event = stop_event
        self.delay = delay
        self.session = requests.Session()
        self.session.headers.update({
            "X-API-Key": "jobboerse-jobsuche",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) JobHunter/1.0",
            "Accept": "application/json",
        })
        self.search_path = self.SEARCH_PATHS[0]
        self.detail_path = self.DETAIL_PATHS[0]

    def _get(self, url, params=None):
        """GET with retries/backoff. Returns parsed JSON, or None for 404."""
        backoff = 2.0
        for attempt in range(5):
            if self.stop_event.is_set():
                return None
            try:
                resp = self.session.get(url, params=params, timeout=30)
            except requests.RequestException as exc:
                self.log(f"  network error ({exc.__class__.__name__}), retry {attempt + 1}/5")
                time.sleep(backoff)
                backoff *= 2
                continue
            if resp.status_code == 200:
                time.sleep(self.delay)
                try:
                    return resp.json()
                except ValueError:
                    self.log("  response was not JSON")
                    return None
            if resp.status_code == 404:
                return None
            if resp.status_code == 403:
                self.log(f"  HTTP 403 (forbidden) for {url.split('/jobsuche-service')[-1][:60]} "
                         f"– endpoint retired or your IP/VPN is blocked")
                return None
            if resp.status_code in (429, 500, 502, 503, 504):
                self.log(f"  HTTP {resp.status_code}, waiting {backoff:.0f}s")
                time.sleep(backoff)
                backoff *= 2
                continue
            self.log(f"  HTTP {resp.status_code}: {resp.text[:200]}")
            return None
        self.log("  giving up after 5 attempts")
        return None

    @staticmethod
    def build_params(was, angebotsart, page, size, days=None, zeitarbeit=True, pav=True):
        params = {"was": was, "angebotsart": angebotsart, "page": page, "size": size}
        if days:
            params["veroeffentlichtseit"] = days
        # Only send the filters when excluding, so endpoints that don't know them aren't confused.
        if not zeitarbeit:
            params["zeitarbeit"] = "false"
        if not pav:
            params["pav"] = "false"
        return params

    def _probe_get(self, path, params):
        """Single raw request for diagnostics. Returns (status, data_or_None, snippet)."""
        try:
            resp = self.session.get(self.BASE + path, params=params, timeout=30)
        except requests.RequestException as exc:
            return "ERR", None, f"{exc.__class__.__name__}: {exc}"[:300]
        snippet = resp.text[:300].replace("\n", " ")
        data = None
        if resp.status_code == 200:
            try:
                data = resp.json()
            except ValueError:
                pass
        return resp.status_code, data, snippet

    def probe(self, angebotsart, test_query):
        """Find a search endpoint that actually returns offers. Returns True if one works."""
        params = self.build_params(test_query, angebotsart, 1, 5)
        for path in self.SEARCH_PATHS:
            status, data, snippet = self._probe_get(path, params)
            offers = extract_offers(data)
            keys = list(data.keys())[:8] if isinstance(data, dict) else []
            self.log(f"  probe {path}: HTTP {status}, {len(offers)} offers, "
                     f"total={total_hits(data)}, keys={keys}")
            if status != 200 or not offers:
                self.log(f"    response: {snippet or '(empty body)'}")
            if status == 200 and offers:
                self.search_path = path
                self.log(f"  using search endpoint {path}")
                sample = offers[0]
                self.log(f"    sample offer fields: {list(sample.keys())[:15]}")
                return True
            time.sleep(self.delay)
        return False

    def search(self, was, angebotsart, page, size, days, zeitarbeit, pav):
        params = self.build_params(was, angebotsart, page, size, days, zeitarbeit, pav)
        return self._get(self.BASE + self.search_path, params)

    def details(self, refnr):
        code = base64.b64encode(refnr.encode("utf-8")).decode("ascii")
        data = self._get(self.BASE + self.detail_path.format(code))
        if data is None and self.detail_path == self.DETAIL_PATHS[0] and not self.stop_event.is_set():
            alt = self.DETAIL_PATHS[1]
            data = self._get(self.BASE + alt.format(code))
            if data is not None:
                self.log(f"  switched detail endpoint to {alt}")
                self.detail_path = alt
        return data


OFFER_ID_KEYS = ("refnr", "referenznummer", "hashId")


def extract_offers(data, _depth=0):
    """Return the list of job offers from a BA search response (robust to version changes)."""
    if _depth > 4:
        return []
    if isinstance(data, list):
        if data and isinstance(data[0], dict) and any(k in data[0] for k in OFFER_ID_KEYS):
            return data
        return []
    if not isinstance(data, dict):
        return []
    if isinstance(data.get("stellenangebote"), list):
        return data["stellenangebote"]
    for value in data.values():
        found = extract_offers(value, _depth + 1)
        if found:
            return found
    return []


def total_hits(data, _depth=0):
    if not isinstance(data, dict) or _depth > 4:
        return None
    for key in ("maxErgebnisse", "totalElements", "total", "anzahlErgebnisse"):
        if key in data:
            try:
                return int(data[key])
            except (TypeError, ValueError):
                pass
    for value in data.values():
        if isinstance(value, dict):
            found = total_hits(value, _depth + 1)
            if found is not None:
                return found
    return None


def normalize_offer(offer):
    refnr = offer.get("refnr") or offer.get("referenznummer") or offer.get("hashId") or ""
    ort = offer.get("arbeitsort") or {}
    if isinstance(ort, list):
        ort = ort[0] if ort else {}
    city = ort.get("ort") or ort.get("region") or ""
    employer = offer.get("arbeitgeber") or ""
    if isinstance(employer, dict):
        employer = employer.get("name", "")
    return {
        "id": "BA:" + refnr,
        "refnr": refnr,
        "source": "BA",
        "title": (offer.get("titel") or offer.get("stellenangebotsTitel") or offer.get("beruf") or "").strip(),
        "beruf": (offer.get("beruf") or "").strip(),
        "employer": str(employer).strip(),
        "city": str(city).strip(),
        "published": (offer.get("aktuelleVeroeffentlichungsdatum") or offer.get("modifikationsTimestamp") or "")[:10],
        "url": f"https://www.arbeitsagentur.de/jobsuche/jobdetail/{refnr}",
        "external_url": offer.get("externeUrl") or "",
        "description": "",
        "queries": [],
    }


def description_from_details(details):
    if not isinstance(details, dict):
        return ""
    for key in ("stellenangebotsBeschreibung", "stellenbeschreibung", "beschreibung"):
        if details.get(key):
            return str(details[key])
    return ""


# ---------------------------------------------------------------------------
# Scoring
# ---------------------------------------------------------------------------
EN_WORDS = {"the", "and", "you", "with", "our", "we", "for", "team", "experience", "your", "are", "will"}
DE_WORDS = {"und", "der", "die", "das", "mit", "wir", "für", "sie", "ihre", "du", "bei", "eine", "ist"}

NUM = r"\d{1,3}(?:[.,\s']\d{3})+|\d+(?:[.,]\d+)?"
CUR = r"(?:€|eur\b|euro\b)"
RE_AMOUNT_CUR_AFTER = re.compile(rf"({NUM})\s*(k|tsd\.?|tausend)?\s*(?:,-|,00)?\s*{CUR}", re.I)
RE_AMOUNT_CUR_BEFORE = re.compile(rf"{CUR}\s*({NUM})\s*(k|tsd\.?|tausend)?", re.I)
RE_RANGE = re.compile(rf"({NUM})\s*(k)?\s*(?:-|–|bis)\s*({NUM})\s*(k|tsd\.?|tausend)?\s*(?:,-|,00)?\s*{CUR}", re.I)


def parse_number(text, suffix):
    text = text.strip()
    if re.fullmatch(r"\d{1,3}(?:[.,\s']\d{3})+", text):
        value = float(re.sub(r"[.,\s']", "", text))
    else:
        value = float(text.replace(",", "."))
    if suffix:
        value *= 1000
    return value


def find_amounts(text):
    amounts = []
    for m in RE_RANGE.finditer(text):
        try:
            low_suffix = m.group(2) or m.group(4)
            amounts.append(parse_number(m.group(1), low_suffix))
        except ValueError:
            pass
    for regex in (RE_AMOUNT_CUR_AFTER, RE_AMOUNT_CUR_BEFORE):
        for m in regex.finditer(text):
            try:
                amounts.append(parse_number(m.group(1), m.group(2)))
            except ValueError:
                pass
    return amounts


def estimate_pay(text, mode):
    """Conservative estimate. mode='annual' -> annual gross; 'monthly' -> monthly gross (trainee pay)."""
    amounts = find_amounts(text)
    if mode == "annual":
        annual = [a for a in amounts if 15000 <= a <= 250000]
        monthly = [a * 12 for a in amounts if 1500 <= a < 15000]
        candidates = annual or monthly
    else:
        candidates = [a for a in amounts if 500 <= a <= 2500]
    return min(candidates) if candidates else None


def detect_language(text):
    words = re.findall(r"[a-zäöüß]+", text.lower())
    en = sum(1 for w in words if w in EN_WORDS)
    de = sum(1 for w in words if w in DE_WORDS)
    if en + de < 5:
        return "?"
    return "EN" if en > de else "DE"


class Scorer:
    def __init__(self, track_cfg):
        self.cfg = track_cfg
        flags = re.I
        self.title_rules = [
            (r["label"], r["weight"], [re.compile(p, flags) for p in r["patterns"]])
            for r in track_cfg.get("title_rules", [])
        ]
        db = track_cfg.get("description_bonus", {})
        self.desc_weight = db.get("weight", 0)
        self.desc_cap = db.get("cap", 0)
        self.desc_patterns = [(p, re.compile(p, flags)) for p in db.get("patterns", [])]
        self.flags = [(f["label"], f["weight"], re.compile(f["pattern"], flags))
                      for f in track_cfg.get("flags", [])]
        self.penalties = [(p["label"], p["weight"], re.compile(p["pattern"], flags))
                          for p in track_cfg.get("penalties", [])]
        self.excludes = [re.compile(p, flags) for p in track_cfg.get("title_excludes", [])]
        self.title_cap = track_cfg.get("title_score_cap", 100)
        self.english_weight = track_cfg.get("english_posting_weight", 0)
        self.salary = track_cfg.get("salary", {})

    def excluded(self, job):
        title = job["title"]
        for rx in self.excludes:
            if rx.search(title):
                return rx.pattern
        return None

    def title_score(self, job):
        text = f"{job['title']} | {job['beruf']}"
        score, reasons = 0, []
        for label, weight, patterns in self.title_rules:
            if any(rx.search(text) for rx in patterns):
                score += weight
                reasons.append(f"+{weight} {label}")
        if score > self.title_cap:
            reasons.append(f"(title score capped at {self.title_cap})")
            score = self.title_cap
        return score, reasons

    def full_score(self, job):
        score, reasons = self.title_score(job)
        desc = job.get("description", "")
        full_text = f"{job['title']}\n{desc}"
        matched_terms = []

        if desc:
            hits = [p for p, rx in self.desc_patterns if rx.search(desc)]
            if hits:
                bonus = min(len(hits) * self.desc_weight, self.desc_cap)
                score += bonus
                reasons.append(f"+{bonus} description keywords ({len(hits)} matched)")
                matched_terms.extend(hits)

        flag_labels = []
        for label, weight, rx in self.flags:
            if rx.search(full_text):
                score += weight
                reasons.append(f"+{weight} {label}")
                flag_labels.append("visa" if "visa" in label.lower() else label)

        for label, weight, rx in self.penalties:
            if rx.search(full_text):
                score += weight
                reasons.append(f"{weight} {label}")
                flag_labels.append(label)

        lang = detect_language(desc or job["title"])
        job["lang"] = lang
        if lang == "EN" and self.english_weight:
            score += self.english_weight
            reasons.append(f"+{self.english_weight} English posting")

        pay = estimate_pay(full_text, self.salary.get("mode", "annual"))
        job["pay_value"] = pay
        if pay is None:
            job["pay_label"] = "unknown"
            if not desc:
                reasons.append("(no description fetched – salary/language not checked)")
        else:
            label, weight = self.salary.get("below_label", ""), self.salary.get("below_weight", 0)
            for th in sorted(self.salary.get("thresholds", []), key=lambda t: -t["min"]):
                if pay >= th["min"]:
                    label, weight = th["label"], th["weight"]
                    break
            job["pay_label"] = f"€{pay:,.0f} – {label}"
            if weight:
                score += weight
                reasons.append(f"{weight:+d} {label}")

        job["score"] = score
        job["reasons"] = reasons
        job["flags"] = ", ".join(flag_labels)
        job["matched_terms"] = matched_terms
        return job


# ---------------------------------------------------------------------------
# Storage (SQLite)
# ---------------------------------------------------------------------------
STATUSES = ("New", "Saved", "Applied", "Interview", "Rejected", "Offer", "Hidden")
LEGAL_FORMS = re.compile(
    r"\b(gmbh|ag|se|kg|kgaa|mbh|co|ug|ohg|gbr|e\.?\s?v|inc|ltd|llc|plc|bv|haftungsbeschränkt)\b", re.I)


def norm_employer(text):
    text = LEGAL_FORMS.sub(" ", (text or "").lower())
    return " ".join(re.sub(r"[^a-z0-9äöüß]+", " ", text).split())


def norm_title(text):
    text = (text or "").lower()
    text = re.sub(r"\([^)]{0,25}\)", " ", text)              # (m/w/d), (all genders) …
    text = re.sub(r"[/:*]\s?(in|innen)\b", "", text)          # Entwickler/in, Kaufmann:frau-style suffixes
    return " ".join(re.sub(r"[^a-z0-9äöüß+#]+", " ", text).split())


class JobStore:
    """One instance per thread (sqlite connections are not shared across threads)."""

    def __init__(self, path):
        self.conn = sqlite3.connect(path, timeout=30)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.executescript("""
            CREATE TABLE IF NOT EXISTS jobs (
                track TEXT NOT NULL, id TEXT NOT NULL, source TEXT,
                title TEXT, beruf TEXT, employer TEXT, city TEXT, published TEXT,
                url TEXT, external_url TEXT, description TEXT, queries TEXT, remote INTEGER DEFAULT 0,
                score INTEGER, reasons TEXT, flags TEXT, pay_label TEXT, lang TEXT, matched_terms TEXT,
                employer_norm TEXT, title_norm TEXT, dup_of TEXT,
                status TEXT DEFAULT 'New', status_changed TEXT,
                first_seen_run INTEGER, last_seen_run INTEGER, first_seen TEXT, last_seen TEXT,
                PRIMARY KEY (track, id)
            );
            CREATE INDEX IF NOT EXISTS ix_jobs_emp ON jobs(track, employer_norm);
            CREATE TABLE IF NOT EXISTS runs (
                run_id INTEGER PRIMARY KEY AUTOINCREMENT, track TEXT, started TEXT,
                finished TEXT, found INTEGER, new INTEGER
            );
        """)
        self.conn.commit()

    def close(self):
        self.conn.close()

    # -- runs --
    def start_run(self, track):
        cur = self.conn.execute("INSERT INTO runs(track, started) VALUES (?, ?)",
                                (track, datetime.now().isoformat(timespec="seconds")))
        self.conn.commit()
        return cur.lastrowid

    def finish_run(self, run_id, found, new):
        self.conn.execute("UPDATE runs SET finished=?, found=?, new=? WHERE run_id=?",
                          (datetime.now().isoformat(timespec="seconds"), found, new, run_id))
        self.conn.commit()

    def latest_run(self, track):
        row = self.conn.execute(
            "SELECT MAX(run_id) FROM runs WHERE track=? AND finished IS NOT NULL", (track,)).fetchone()
        return row[0] if row else None

    # -- jobs --
    def known_descriptions(self, track, ids):
        out = {}
        ids = list(ids)
        for i in range(0, len(ids), 500):
            chunk = ids[i:i + 500]
            q = f"SELECT id, title, description FROM jobs WHERE track=? AND id IN ({','.join('?' * len(chunk))})"
            for row in self.conn.execute(q, [track, *chunk]):
                if row["description"]:
                    out[row["id"]] = (row["title"], row["description"])
        return out

    def _find_duplicate(self, track, job, emp_n, title_n):
        if not emp_n or not title_n:
            return None
        rows = self.conn.execute(
            "SELECT id, title_norm FROM jobs WHERE track=? AND employer_norm=? AND id<>? "
            "AND dup_of IS NULL AND source<>?", (track, emp_n, job["id"], job["source"])).fetchall()
        for row in rows:
            if difflib.SequenceMatcher(None, title_n, row["title_norm"] or "").ratio() >= 0.88:
                return row["id"]
        return None

    def save_results(self, track, run_id, jobs):
        now = datetime.now().isoformat(timespec="seconds")
        new_count = dup_count = 0
        for job in jobs:
            emp_n, title_n = norm_employer(job["employer"]), norm_title(job["title"])
            payload = {
                "source": job["source"], "title": job["title"], "beruf": job.get("beruf", ""),
                "employer": job["employer"], "city": job["city"], "published": job["published"],
                "url": job["url"], "external_url": job.get("external_url", ""),
                "description": job.get("description", ""),
                "queries": json.dumps(job.get("queries", []), ensure_ascii=False),
                "remote": 1 if job.get("remote") else 0,
                "score": job.get("score", 0),
                "reasons": json.dumps(job.get("reasons", []), ensure_ascii=False),
                "flags": job.get("flags", ""), "pay_label": job.get("pay_label", ""),
                "lang": job.get("lang", ""),
                "matched_terms": json.dumps(job.get("matched_terms", []), ensure_ascii=False),
                "employer_norm": emp_n, "title_norm": title_n,
            }
            exists = self.conn.execute("SELECT description, employer, city, published, external_url, beruf FROM jobs WHERE track=? AND id=?",
                                       (track, job["id"])).fetchone()
            if exists:
                # A sparse later sighting (alert email, import) must not blank what an earlier source stored.
                for key in ("description", "employer", "city", "published", "external_url", "beruf"):
                    if not payload[key] and exists[key]:
                        payload[key] = exists[key]
                sets = ", ".join(f"{k}=?" for k in payload)
                self.conn.execute(
                    f"UPDATE jobs SET {sets}, last_seen_run=?, last_seen=? WHERE track=? AND id=?",
                    [*payload.values(), run_id, now, track, job["id"]])
            else:
                dup_of = self._find_duplicate(track, job, emp_n, title_n)
                cols = ["track", "id", *payload.keys(), "dup_of", "status",
                        "first_seen_run", "last_seen_run", "first_seen", "last_seen"]
                vals = [track, job["id"], *payload.values(), dup_of, "New", run_id, run_id, now, now]
                self.conn.execute(
                    f"INSERT INTO jobs ({', '.join(cols)}) VALUES ({', '.join('?' * len(cols))})", vals)
                if dup_of:
                    dup_count += 1
                else:
                    new_count += 1
        self.conn.commit()
        return new_count, dup_count

    def load_track(self, track):
        """Primary jobs for a track, with sources merged from their duplicates."""
        latest = self.latest_run(track)
        rows = [dict(r) for r in self.conn.execute("SELECT * FROM jobs WHERE track=?", (track,))]
        dup_sources = {}
        for r in rows:
            if r["dup_of"]:
                dup_sources.setdefault(r["dup_of"], set()).add(r["source"])
        out = []
        for r in rows:
            if r["dup_of"]:
                continue
            for key in ("queries", "reasons", "matched_terms"):
                try:
                    r[key] = json.loads(r[key] or "[]")
                except ValueError:
                    r[key] = []
            r["sources"] = "+".join(sorted({r["source"]} | dup_sources.get(r["id"], set())))
            r["new"] = "★" if latest is not None and r["first_seen_run"] == latest else ""
            out.append(r)
        return out

    def set_status(self, track, job_id, status):
        self.conn.execute("UPDATE jobs SET status=?, status_changed=? WHERE track=? AND id=?",
                          (status, datetime.now().isoformat(timespec="seconds"), track, job_id))
        self.conn.commit()

    def rescore(self, track, scorer):
        rows = [dict(r) for r in self.conn.execute("SELECT * FROM jobs WHERE track=?", (track,))]
        for r in rows:
            job = {k: r[k] for k in ("id", "source", "title", "beruf", "employer", "city",
                                     "published", "url", "external_url", "description")}
            job["remote"] = bool(r["remote"])
            for k in ("title", "beruf", "employer", "city", "description"):
                job[k] = job[k] or ""
            scorer.full_score(job)
            add_source_flags(job)
            self.conn.execute(
                "UPDATE jobs SET score=?, reasons=?, flags=?, pay_label=?, lang=?, matched_terms=? "
                "WHERE track=? AND id=?",
                (job["score"], json.dumps(job["reasons"], ensure_ascii=False), job["flags"],
                 job["pay_label"], job["lang"], json.dumps(job["matched_terms"], ensure_ascii=False),
                 track, r["id"]))
        self.conn.commit()
        return len(rows)


def add_source_flags(job):
    if job.get("remote"):
        job["flags"] = ", ".join(x for x in (job.get("flags", ""), "remote") if x)


# ---------------------------------------------------------------------------
# Arbeitnow
# ---------------------------------------------------------------------------
ARBEITNOW_URL = "https://www.arbeitnow.com/api/job-board-api"


def html_to_text(raw):
    text = re.sub(r"(?i)<br\s*/?>|</p>|</li>|</h\d>|</div>", "\n", raw or "")
    text = re.sub(r"(?i)<li[^>]*>", "• ", text)
    text = html.unescape(re.sub(r"<[^>]+>", "", text))
    return re.sub(r"\n\s*\n+", "\n\n", text).strip()


def collect_arbeitnow(profile, track_key, days, scorer, log, msg_queue, stop_event):
    an_cfg = profile["arbeitnow"]
    track_cfg = profile[track_key]
    max_pages = int(an_cfg.get("max_pages", 10))
    delay = float(an_cfg.get("request_delay_seconds", 0.5))
    require_rx = feed_title_rx(track_cfg) if track_key == "track_b" else None
    min_ts = track_cfg.get("min_title_score_for_details", 0)
    cutoff = time.time() - days * 86400

    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0 JobHunter/1.0", "Accept": "application/json"})
    log(f"--- Arbeitnow feed (up to {max_pages} pages, last {days} days) ---")
    jobs, seen, skipped = [], 0, 0
    for page in range(1, max_pages + 1):
        if stop_event.is_set():
            break
        data = None
        for attempt in range(3):
            try:
                resp = session.get(ARBEITNOW_URL, params={"page": page}, timeout=30)
                if resp.status_code == 200:
                    data = resp.json()
                    break
                log(f"  Arbeitnow page {page}: HTTP {resp.status_code} {resp.text[:120]}")
                if resp.status_code not in (429, 500, 502, 503, 504):
                    break
            except (requests.RequestException, ValueError) as exc:
                log(f"  Arbeitnow page {page}: {exc.__class__.__name__}, retry {attempt + 1}/3")
            time.sleep(2 * (attempt + 1))
        items = (data or {}).get("data") or []
        if not items:
            break
        older = 0
        for item in items:
            seen += 1
            created = item.get("created_at") or 0
            try:
                created = float(created)
            except (TypeError, ValueError):
                created = 0
            if created and created < cutoff:
                older += 1
                continue
            job = {
                "id": "AN:" + str(item.get("slug", "")),
                "refnr": "",
                "source": "Arbeitnow",
                "title": (item.get("title") or "").strip(),
                "beruf": ", ".join(item.get("tags") or []),
                "employer": (item.get("company_name") or "").strip(),
                "city": (item.get("location") or "").strip(),
                "published": datetime.fromtimestamp(created).strftime("%Y-%m-%d") if created else "",
                "url": item.get("url") or "",
                "external_url": "",
                "description": html_to_text(item.get("description", "")),
                "queries": ["Arbeitnow feed"],
                "remote": bool(item.get("remote")),
            }
            if job["id"] == "AN:" or scorer.excluded(job):
                skipped += 1
                continue
            if require_rx and not require_rx.search(job["title"]):
                skipped += 1
                continue
            if scorer.title_score(job)[0] < min_ts:
                skipped += 1
                continue
            jobs.append(job)
        msg_queue.put(("progress", (page, max_pages, f"Arbeitnow page {page}/{max_pages}, {len(jobs)} relevant")))
        if older == len(items):
            log(f"  page {page}: all postings older than {days} days, stopping")
            break
        time.sleep(delay)
    log(f"  Arbeitnow: {seen} postings read, {len(jobs)} relevant, {skipped} filtered out by title rules")
    return jobs


# ---------------------------------------------------------------------------
# Company career boards (Greenhouse, Lever, Ashby, Personio, Recruitee, SmartRecruiters)
# ---------------------------------------------------------------------------
ATS_TYPES = ("greenhouse", "lever", "ashby", "personio", "recruitee", "smartrecruiters")
ATS_HELP = {
    "greenhouse": "boards.greenhouse.io/<board>  or  job-boards.greenhouse.io/<board>",
    "lever": "jobs.lever.co/<board>  or  jobs.eu.lever.co/<board>",
    "ashby": "jobs.ashbyhq.com/<board>",
    "personio": "<board>.jobs.personio.de",
    "recruitee": "<board>.recruitee.com",
    "smartrecruiters": "jobs.smartrecruiters.com/<board>",
}
ATS_URL_PATTERNS = (
    ("greenhouse", r"boards-api(?:\.eu)?\.greenhouse\.io/v1/boards/([\w.-]+)"),
    ("greenhouse", r"(?:job-)?boards(?:\.eu)?\.greenhouse\.io/(?:embed/job_board\?for=)?([\w.-]+)"),
    ("lever", r"jobs\.(?:eu\.)?lever\.co/([\w.-]+)"),
    ("ashby", r"jobs\.ashbyhq\.com/([^/?#]+)"),
    ("personio", r"([\w-]+)\.jobs\.personio\.(?:de|com)"),
    ("recruitee", r"([\w-]+)\.recruitee\.com"),
    ("smartrecruiters", r"(?:jobs|careers)\.smartrecruiters\.com/([\w.-]+)"),
)


def parse_careers_url(url):
    """Return (ats, board) from a careers-page URL, or (None, None)."""
    for ats, pattern in ATS_URL_PATTERNS:
        m = re.search(pattern, url or "", re.I)
        if m:
            return ats, urllib.parse.unquote(m.group(1))
    return None, None


def load_companies():
    if not os.path.exists(COMPANIES_PATH):
        save_companies([])
        return []
    with open(COMPANIES_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)
    return data.get("companies", []) if isinstance(data, dict) else data


def save_companies(companies):
    with open(COMPANIES_PATH, "w", encoding="utf-8") as f:
        json.dump({"companies": companies}, f, ensure_ascii=False, indent=2)


def _get(session, url, params=None):
    """Returns (status, response or None). Never raises for HTTP errors."""
    try:
        resp = session.get(url, params=params, timeout=30)
        return resp.status_code, resp
    except requests.RequestException as exc:
        return f"ERR {exc.__class__.__name__}", None


def _json(resp):
    try:
        return resp.json()
    except ValueError:
        return None


def _date(value):
    """ISO string or epoch (s/ms) -> YYYY-MM-DD."""
    if not value:
        return ""
    if isinstance(value, (int, float)):
        ts = value / 1000 if value > 1e11 else value
        return datetime.fromtimestamp(ts).strftime("%Y-%m-%d")
    return str(value)[:10]


def fetch_company_jobs(company, session, detail_filter=None, delay=0.5):
    """
    Return (jobs, info). jobs are normalized dicts; info is a short status string.
    detail_filter(job) decides which jobs get an extra description request (SmartRecruiters only).
    Raises RuntimeError with a readable message when the board can't be read.
    """
    ats = (company.get("ats") or "").lower()
    board = (company.get("board") or "").strip()
    name = company.get("name") or board
    if ats not in ATS_TYPES or not board:
        raise RuntimeError("ATS type or board ID missing")
    q_board = urllib.parse.quote(board, safe="")
    jobs = []

    def make(job_id, title, city, published, url, description, remote=False):
        return {
            "id": f"CO:{ats}:{board}:{job_id}",
            "refnr": "",
            "source": f"Company:{name}",
            "title": (title or "").strip(),
            "beruf": "",
            "employer": name,
            "city": (city or "").strip(),
            "published": published,
            "url": url or "",
            "external_url": "",
            "description": description or "",
            "queries": [f"{ats}:{board}"],
            "remote": bool(remote),
        }

    if ats == "greenhouse":
        data = None
        for host in ("boards-api.greenhouse.io", "boards-api.eu.greenhouse.io"):
            status, resp = _get(session, f"https://{host}/v1/boards/{q_board}/jobs", {"content": "true"})
            if status == 200:
                data = _json(resp)
                break
        if not isinstance(data, dict):
            raise RuntimeError(f"Greenhouse board '{board}' not found (HTTP {status})")
        for j in data.get("jobs", []):
            desc = html_to_text(html.unescape(j.get("content") or ""))
            city = (j.get("location") or {}).get("name", "")
            jobs.append(make(j.get("id"), j.get("title"), city,
                             _date(j.get("first_published") or j.get("updated_at")),
                             j.get("absolute_url"), desc))

    elif ats == "lever":
        data = None
        for host in ("api.lever.co", "api.eu.lever.co"):
            status, resp = _get(session, f"https://{host}/v0/postings/{q_board}", {"mode": "json"})
            if status == 200 and isinstance(_json(resp), list):
                data = _json(resp)
                break
        if data is None:
            raise RuntimeError(f"Lever board '{board}' not found (HTTP {status})")
        for j in data:
            cats = j.get("categories") or {}
            parts = [j.get("descriptionPlain") or ""]
            for lst in j.get("lists") or []:
                parts.append(f"{lst.get('text', '')}\n{html_to_text(lst.get('content', ''))}")
            parts.append(j.get("additionalPlain") or "")
            city = cats.get("location") or ", ".join(cats.get("allLocations") or [])
            jobs.append(make(j.get("id"), j.get("text"), city, _date(j.get("createdAt")),
                             j.get("hostedUrl"), "\n\n".join(p for p in parts if p),
                             remote=(j.get("workplaceType") == "remote")))

    elif ats == "ashby":
        status, resp = _get(session, f"https://api.ashbyhq.com/posting-api/job-board/{q_board}",
                            {"includeCompensation": "true"})
        data = _json(resp) if status == 200 else None
        if not isinstance(data, dict):
            raise RuntimeError(f"Ashby board '{board}' not found (HTTP {status})")
        for j in data.get("jobs", []):
            if j.get("isListed") is False:
                continue
            desc = j.get("descriptionPlain") or html_to_text(j.get("descriptionHtml") or "")
            comp = (j.get("compensation") or {}).get("compensationTierSummary")
            if comp:
                desc += f"\n\nCompensation: {comp}"
            locs = [j.get("location") or ""] + [
                (x or {}).get("location", "") for x in (j.get("secondaryLocations") or [])]
            jobs.append(make(j.get("id"), j.get("title"), ", ".join(x for x in locs if x),
                             _date(j.get("publishedAt")), j.get("jobUrl"), desc,
                             remote=j.get("isRemote")))

    elif ats == "personio":
        import xml.etree.ElementTree as ET
        root = domain = None
        for dom in ("jobs.personio.de", "jobs.personio.com"):
            status, resp = _get(session, f"https://{q_board}.{dom}/xml")
            if status == 200:
                try:
                    root = ET.fromstring(resp.content)
                    domain = dom
                    break
                except ET.ParseError:
                    pass
        if root is None:
            raise RuntimeError(f"Personio board '{board}' not found (HTTP {status})")
        for pos in root.iter("position"):
            pid = (pos.findtext("id") or "").strip()
            parts = []
            for jd in pos.iter("jobDescription"):
                parts.append(f"{jd.findtext('name') or ''}\n{html_to_text(jd.findtext('value') or '')}")
            office = pos.findtext("office") or ""
            extra = [pos.findtext(t) for t in ("employmentType", "schedule", "seniority")]
            desc = "\n\n".join(parts + [", ".join(x for x in extra if x)])
            jobs.append(make(pid, pos.findtext("name"), office, _date(pos.findtext("createdAt")),
                             f"https://{board}.{domain}/job/{pid}", desc))

    elif ats == "recruitee":
        status, resp = _get(session, f"https://{q_board}.recruitee.com/api/offers/")
        data = _json(resp) if status == 200 else None
        if not isinstance(data, dict):
            raise RuntimeError(f"Recruitee board '{board}' not found (HTTP {status})")
        for j in data.get("offers", []):
            desc = html_to_text((j.get("description") or "") + "\n" + (j.get("requirements") or ""))
            city = ", ".join(x for x in (j.get("city"), j.get("country")) if x) or j.get("location", "")
            jobs.append(make(j.get("id"), j.get("title"), city,
                             _date(j.get("published_at") or j.get("created_at")),
                             j.get("careers_url"), desc, remote=j.get("remote")))

    elif ats == "smartrecruiters":
        base = f"https://api.smartrecruiters.com/v1/companies/{q_board}/postings"
        items, offset = [], 0
        for _ in range(5):  # up to 500 postings
            status, resp = _get(session, base, {"limit": 100, "offset": offset})
            data = _json(resp) if status == 200 else None
            if not isinstance(data, dict):
                if not items:
                    raise RuntimeError(f"SmartRecruiters company '{board}' not found (HTTP {status})")
                break
            content = data.get("content") or []
            items.extend(content)
            offset += len(content)
            if not content or offset >= int(data.get("totalFound") or 0):
                break
            time.sleep(delay)
        for j in items:
            loc = j.get("location") or {}
            city = loc.get("fullLocation") or ", ".join(x for x in (loc.get("city"), loc.get("country")) if x)
            job = make(j.get("id"), j.get("name"), city, _date(j.get("releasedDate")),
                       f"https://jobs.smartrecruiters.com/{board}/{j.get('id')}", "",
                       remote=loc.get("remote"))
            if detail_filter and detail_filter(job):
                st, dresp = _get(session, f"{base}/{j.get('id')}")
                detail = _json(dresp) if st == 200 else None
                if isinstance(detail, dict):
                    sections = ((detail.get("jobAd") or {}).get("sections") or {})
                    job["description"] = "\n\n".join(
                        f"{(sec or {}).get('title', '')}\n{html_to_text((sec or {}).get('text', ''))}"
                        for sec in sections.values() if isinstance(sec, dict))
                    job["url"] = detail.get("postingUrl") or job["url"]
                time.sleep(delay)
            jobs.append(job)

    return jobs, f"{len(jobs)} postings"


def feed_title_rx(track_cfg):
    pattern = track_cfg.get("feed_title_require") or track_cfg.get("arbeitnow_title_require")
    return re.compile(pattern, re.I) if pattern else None


def collect_companies(profile, track_key, days, scorer, log, msg_queue, stop_event):
    co_cfg = profile["companies"]
    track_cfg = profile[track_key]
    try:
        companies = load_companies()
    except (OSError, json.JSONDecodeError) as exc:
        log(f"--- Company boards: cannot read {COMPANIES_PATH}: {exc}")
        return []
    selected = [c for c in companies if c.get("enabled", True) and track_key in c.get("tracks", ["track_a"])]
    if not selected:
        log("--- Company boards: none configured for this track (use 'Companies…') ---")
        return []
    loc_rx = re.compile(co_cfg.get("location_regex") or ".", re.I)
    require_rx = feed_title_rx(track_cfg) if track_key == "track_b" else None
    min_ts = track_cfg.get("min_title_score_for_details", 0)
    delay = float(co_cfg.get("request_delay_seconds", 0.5))

    def relevant(job):
        if scorer.excluded(job):
            return False
        if require_rx and not require_rx.search(job["title"]):
            return False
        if job["city"] and not job["remote"] and not loc_rx.search(job["city"]):
            return False
        return scorer.title_score(job)[0] >= min_ts

    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0 JobHunter/1.0", "Accept": "application/json"})
    log(f"--- Company boards: {len(selected)} companies (open postings only, no date filter) ---")
    out = []
    for i, company in enumerate(selected, 1):
        if stop_event.is_set():
            break
        label = f"{company.get('name')} ({company.get('ats')}:{company.get('board')})"
        try:
            jobs, _info = fetch_company_jobs(company, session, detail_filter=relevant, delay=delay)
        except RuntimeError as exc:
            log(f"  {label}: {exc}")
            continue
        except Exception as exc:  # one broken board must not stop the run
            log(f"  {label}: unexpected error {exc.__class__.__name__}: {exc}")
            continue
        kept = [j for j in jobs if relevant(j)]
        out.extend(kept)
        log(f"  {label}: {len(jobs)} postings, {len(kept)} relevant")
        msg_queue.put(("progress", (i, len(selected), f"Company boards {i}/{len(selected)}")))
        time.sleep(delay)
    return out


# ---------------------------------------------------------------------------
# Search worker
# ---------------------------------------------------------------------------
def collect_ba(profile, track_key, days, scorer, store, log, msg_queue, stop_event):
    cfg = profile[track_key]
    ba_cfg = profile["ba"]
    client = BAClient(log, stop_event, delay=float(ba_cfg.get("request_delay_seconds", 0.4)))

    jobs = {}
    excluded_ids = set()
    queries = cfg.get("queries", [])
    log(f"--- Bundesagentur: {len(queries)} queries ---")
    log("Checking which BA search endpoint works…")
    probe_query = "Informatiker" if cfg["angebotsart"] == 1 else "Fachinformatiker"
    if not client.probe(cfg["angebotsart"], probe_query):
        log("No BA endpoint returned results for a basic test search — skipping BA this run.")
        log("Things to try: switch VPN server/country, then click 'Test connection'.")
        return []

    for qi, q in enumerate(queries, 1):
        if stop_event.is_set():
            break
        log(f"[{qi}/{len(queries)}] searching '{q}'")
        for page in range(1, int(ba_cfg.get("pages_per_query", 2)) + 1):
            if stop_event.is_set():
                break
            data = client.search(
                q, cfg["angebotsart"], page, int(ba_cfg.get("page_size", 50)), days,
                bool(ba_cfg.get("include_temp_agencies", True)),
                bool(ba_cfg.get("include_private_recruiters", True)),
            )
            offers = extract_offers(data)
            if page == 1:
                hits = total_hits(data)
                log(f"  {hits if hits is not None else len(offers)} hits")
            if not offers:
                break
            for raw in offers:
                job = normalize_offer(raw)
                if not job["refnr"]:
                    continue
                if job["id"] in jobs:
                    if q not in jobs[job["id"]]["queries"]:
                        jobs[job["id"]]["queries"].append(q)
                    continue
                if job["id"] in excluded_ids:
                    continue
                if scorer.excluded(job):
                    excluded_ids.add(job["id"])
                    continue
                job["queries"].append(q)
                jobs[job["id"]] = job
            if len(offers) < int(ba_cfg.get("page_size", 50)):
                break
        msg_queue.put(("progress", (qi, len(queries), f"BA query {qi}/{len(queries)}, {len(jobs)} unique jobs")))

    log(f"BA unique jobs: {len(jobs)} (excluded by title rules: {len(excluded_ids)})")

    # Reuse descriptions already stored from earlier runs.
    known = store.known_descriptions(track_key, jobs.keys())
    for job_id, (title, desc) in known.items():
        jobs[job_id]["description"] = desc
        if title:
            jobs[job_id]["title"] = title

    min_ts = cfg.get("min_title_score_for_details", 0)
    ranked = []
    for job in jobs.values():
        ts, _ = scorer.title_score(job)
        if ts >= min_ts and not job["description"]:
            ranked.append((ts, job))
    ranked.sort(key=lambda x: -x[0])
    limit = int(ba_cfg.get("max_detail_fetches", 200))
    to_fetch = [j for _, j in ranked[:limit]]
    log(f"Fetching details for {len(to_fetch)} jobs ({len(known)} already stored, "
        f"title score ≥ {min_ts}, limit {limit})")

    for i, job in enumerate(to_fetch, 1):
        if stop_event.is_set():
            break
        details = client.details(job["refnr"])
        job["description"] = description_from_details(details)
        if isinstance(details, dict):
            real_title = details.get("stellenangebotsTitel") or details.get("titel")
            if real_title:
                job["title"] = str(real_title).strip()
        if i % 20 == 0:
            log(f"  details {i}/{len(to_fetch)}")
    return list(jobs.values())


def make_keep(track_key, track_cfg, scorer):
    """Same relevance gate the Arbeitnow feed uses, for the extra sources."""
    require_rx = feed_title_rx(track_cfg) if track_key == "track_b" else None
    min_ts = track_cfg.get("min_title_score_for_details", 0)

    def keep(job):
        if scorer.excluded(job):
            return False
        if require_rx and not require_rx.search(job["title"]):
            return False
        return scorer.title_score(job)[0] >= min_ts
    return keep


def unique_jobs(jobs):
    """save_results expects one dict per id per run: keep the first, merge queries."""
    out = {}
    for job in jobs:
        first = out.setdefault(job["id"], job)
        if first is not job:
            first["queries"] += [q for q in job.get("queries", []) if q not in first["queries"]]
    return list(out.values())


def run_search(profile, db_path, track_key, days, msg_queue, stop_event):
    def log(text):
        msg_queue.put(("log", text))

    cfg = profile[track_key]
    store = JobStore(db_path)
    scorer = Scorer(cfg)
    run_id = store.start_run(track_key)
    log(f"=== {cfg.get('label', track_key)}: last {days} days ===")

    jobs = []
    if profile["ba"].get("enabled", True):
        jobs += collect_ba(profile, track_key, days, scorer, store, log, msg_queue, stop_event)
    if profile["arbeitnow"].get("enabled", True) and not stop_event.is_set():
        jobs += collect_arbeitnow(profile, track_key, days, scorer, log, msg_queue, stop_event)
    if profile["companies"].get("enabled", True) and not stop_event.is_set():
        jobs += collect_companies(profile, track_key, days, scorer, log, msg_queue, stop_event)
    keep = make_keep(track_key, cfg, scorer)
    secrets = sources_extra.load_secrets(os.path.dirname(os.path.abspath(db_path)), log)
    queries = cfg.get("queries", [])
    extra = (
        # (profile key, collector, args) — track_X.jobspy_queries overrides the track's queries for JobSpy only.
        ("jobspy", sources_extra.collect_jobspy, (cfg.get("jobspy_queries") or queries, days)),
        ("adzuna", sources_extra.collect_adzuna, (secrets, queries, days)),
        ("jooble", sources_extra.collect_jooble, (secrets, queries, days)),
        ("email_alerts", sources_extra.collect_email_alerts, (secrets, days)),
    )
    for name, collector, args in extra:
        if profile[name].get("enabled", True) and not stop_event.is_set():
            try:  # a broken extra source must never discard what BA & co. already collected
                jobs += collector(profile[name], *args, keep, log, msg_queue, stop_event)
            except Exception as exc:
                hint = " (run: pip install python-jobspy)" if isinstance(exc, ImportError) else ""
                log(f"--- {name} failed, skipped: {exc.__class__.__name__}: {exc}{hint}")

    jobs = unique_jobs(jobs)
    # Alert-email / feed jobs often lack text: reuse descriptions stored by earlier runs.
    missing = [j["id"] for j in jobs if not j.get("description")]
    known = store.known_descriptions(track_key, missing)
    for job in jobs:
        if job["id"] in known:
            job["description"] = known[job["id"]][1]
    for job in jobs:
        scorer.full_score(job)
        add_source_flags(job)
    new_count, dup_count = store.save_results(track_key, run_id, jobs)
    store.finish_run(run_id, len(jobs), new_count)
    if stop_event.is_set():
        log("Stopped by user — saved what was collected so far.")
    log(f"Done: {len(jobs)} jobs scored and saved — {new_count} new, "
        f"{dup_count} merged as cross-source duplicates.")
    msg_queue.put(("done", track_key))


def run_connection_test(profile, msg_queue, stop_event):
    def log(text):
        msg_queue.put(("log", text))

    client = BAClient(log, stop_event, delay=0.5)
    log("=== Connection test ===")
    for art, q in ((1, "Informatiker"), (4, "Fachinformatiker")):
        log(f"BA search test: angebotsart={art}, was='{q}'")
        if not client.probe(art, q):
            log("  -> no working search endpoint for this offer type")
            continue
        data = client.search(q, art, 1, 5, int(profile["ba"].get("published_within_days", 30)), True, True)
        offers = extract_offers(data)
        log(f"  same search with date filter: {len(offers)} offers")
        if offers:
            refnr = offers[0].get("refnr") or offers[0].get("referenznummer") or ""
            details = client.details(refnr) if refnr else None
            desc = description_from_details(details)
            keys = list(details.keys())[:12] if isinstance(details, dict) else []
            log(f"  detail test for {refnr}: {'OK' if desc else 'NO DESCRIPTION'}, "
                f"{len(desc)} chars, keys={keys}")
    log("Arbeitnow test: page 1")
    try:
        resp = requests.get(ARBEITNOW_URL, params={"page": 1}, timeout=30,
                            headers={"User-Agent": "Mozilla/5.0 JobHunter/1.0"})
        items = resp.json().get("data", []) if resp.status_code == 200 else []
        log(f"  HTTP {resp.status_code}, {len(items)} postings"
            + (f", first: {items[0].get('title', '')!r}" if items else f", body: {resp.text[:150]}"))
    except (requests.RequestException, ValueError) as exc:
        log(f"  failed: {exc.__class__.__name__}: {exc}")
    log("=== Connection test finished — copy this log if anything failed ===")
    msg_queue.put(("done", None))


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------
COLUMNS = (
    ("new", "★", 30, "center"),
    ("score", "Score", 55, "e"),
    ("status", "Status", 80, "w"),
    ("title", "Title", 320, "w"),
    ("employer", "Employer", 190, "w"),
    ("city", "City", 110, "w"),
    ("published", "Published", 85, "w"),
    ("sources", "Source", 150, "w"),
    ("pay_label", "Salary / pay", 210, "w"),
    ("lang", "Lang", 45, "center"),
    ("flags", "Flags", 200, "w"),
)
STATUS_FILTERS = ("Active (hide Rejected/Hidden)", "All", *STATUSES)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1450x880")
        self.minsize(1000, 600)

        self.profile_names = ensure_profiles()
        start = DEFAULT_PROFILE_NAME if DEFAULT_PROFILE_NAME in self.profile_names else self.profile_names[0]
        self.profile_var = tk.StringVar(value=start)
        self.profile_name = None
        self.profile_path = self.db_path = None
        self.profile = json.loads(json.dumps(DEFAULT_PROFILE))  # placeholder until _open_profile()
        self.store = None
        self.track_buttons = {}

        self.msg_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None
        self.rows = []
        self.by_iid = {}
        self.sort_state = ("score", True)

        self.track_var = tk.StringVar(value="track_a")
        self.days_var = tk.IntVar(value=int(self.profile["ba"].get("published_within_days", 30)))
        self.min_score_var = tk.StringVar(value="10")
        self.filter_var = tk.StringVar()
        self.status_filter_var = tk.StringVar(value=STATUS_FILTERS[0])
        self.only_new_var = tk.BooleanVar(value=False)
        self.job_status_var = tk.StringVar()
        self.status_var = tk.StringVar()

        self._build_ui()
        self._open_profile(start)
        self.after(150, self._poll_queue)

    # ---- layout -----------------------------------------------------------
    def _build_ui(self):
        prof_row = ttk.Frame(self, padding=(6, 6, 6, 0))
        prof_row.pack(fill="x")
        ttk.Label(prof_row, text="Profile:").pack(side="left")
        self.profile_box = ttk.Combobox(prof_row, textvariable=self.profile_var, values=self.profile_names,
                                        state="readonly", width=24)
        self.profile_box.pack(side="left", padx=4)
        self.profile_box.bind("<<ComboboxSelected>>", self._on_profile_selected)
        self.new_profile_btn = ttk.Button(prof_row, text="New profile…", command=self._new_profile)
        self.new_profile_btn.pack(side="left", padx=3)
        self.profile_info = ttk.Label(prof_row, foreground="#555")
        self.profile_info.pack(side="left", padx=10)

        top = ttk.Frame(self, padding=6)
        top.pack(fill="x")

        ttk.Label(top, text="Track:").pack(side="left")
        for key in TRACKS:
            btn = ttk.Radiobutton(top, text=self.profile[key].get("label", key), value=key,
                                  variable=self.track_var, command=self._reload_rows)
            btn.pack(side="left", padx=4)
            self.track_buttons[key] = btn

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Label(top, text="Last days:").pack(side="left")
        ttk.Spinbox(top, from_=1, to=100, width=5, textvariable=self.days_var).pack(side="left", padx=4)

        self.run_btn = ttk.Button(top, text="Run search", command=self._start)
        self.run_btn.pack(side="left", padx=4)
        self.stop_btn = ttk.Button(top, text="Stop", command=self._stop, state="disabled")
        self.stop_btn.pack(side="left", padx=4)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(top, text="Edit profile", command=self._edit_profile).pack(side="left", padx=3)
        ttk.Button(top, text="Reload profile", command=self._reload_profile).pack(side="left", padx=3)
        ttk.Button(top, text="Rescore", command=self._rescore).pack(side="left", padx=3)
        ttk.Button(top, text="Companies…", command=self._open_companies).pack(side="left", padx=3)
        ttk.Button(top, text="Ausbildung portals…", command=self._open_portals).pack(side="left", padx=3)
        ttk.Button(top, text="Test connection", command=self._test_connection).pack(side="left", padx=3)

        filt = ttk.Frame(self, padding=(6, 0, 6, 6))
        filt.pack(fill="x")
        ttk.Label(filt, text="Min score:").pack(side="left")
        ttk.Entry(filt, width=6, textvariable=self.min_score_var).pack(side="left", padx=4)
        ttk.Label(filt, text="Status:").pack(side="left", padx=(12, 0))
        ttk.Combobox(filt, textvariable=self.status_filter_var, values=STATUS_FILTERS,
                     state="readonly", width=28).pack(side="left", padx=4)
        ttk.Checkbutton(filt, text="Only ★ new from last run", variable=self.only_new_var,
                        command=self._refresh_table).pack(side="left", padx=8)
        ttk.Label(filt, text="Text filter:").pack(side="left", padx=(12, 0))
        ttk.Entry(filt, width=34, textvariable=self.filter_var).pack(side="left", padx=4)
        self.min_score_var.trace_add("write", lambda *_: self._refresh_table())
        self.filter_var.trace_add("write", lambda *_: self._refresh_table())
        self.status_filter_var.trace_add("write", lambda *_: self._refresh_table())
        self.progress = ttk.Progressbar(filt, length=200, mode="determinate")
        self.progress.pack(side="right")
        ttk.Button(filt, text="Export shown to Excel", command=self._export).pack(side="right", padx=8)

        paned = ttk.PanedWindow(self, orient="vertical")
        paned.pack(fill="both", expand=True, padx=6)

        table_frame = ttk.Frame(paned)
        self.tree = ttk.Treeview(table_frame, columns=[c[0] for c in COLUMNS], show="headings",
                                 selectmode="browse")
        for key, heading, width, anchor in COLUMNS:
            self.tree.heading(key, text=heading, command=lambda k=key: self._sort_by(k))
            self.tree.column(key, width=width, anchor=anchor, stretch=key == "title")
        ysb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Double-1>", lambda _e: self._open_selected())
        self.tree.tag_configure("muted", foreground="#888888")
        paned.add(table_frame, weight=3)

        detail_frame = ttk.Frame(paned)
        btns = ttk.Frame(detail_frame)
        btns.pack(fill="x")
        ttk.Button(btns, text="Open posting", command=self._open_selected).pack(side="left")
        ttk.Button(btns, text="Open external link", command=self._open_external).pack(side="left", padx=4)
        ttk.Separator(btns, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Label(btns, text="Set status:").pack(side="left")
        status_box = ttk.Combobox(btns, textvariable=self.job_status_var, values=STATUSES,
                                  state="readonly", width=12)
        status_box.pack(side="left", padx=4)
        status_box.bind("<<ComboboxSelected>>", self._on_status_change)
        self.detail = tk.Text(detail_frame, wrap="word", height=12, state="disabled")
        dsb = ttk.Scrollbar(detail_frame, orient="vertical", command=self.detail.yview)
        self.detail.configure(yscrollcommand=dsb.set)
        self.detail.pack(side="left", fill="both", expand=True)
        dsb.pack(side="right", fill="y")
        self.detail.tag_configure("h", font=("Segoe UI", 11, "bold"))
        self.detail.tag_configure("hit", background="#fff2a8")
        self.detail.tag_configure("bad", foreground="#b00020")
        self.detail.tag_configure("good", foreground="#1b7f3b")
        paned.add(detail_frame, weight=2)

        log_frame = ttk.Frame(paned)
        self.log_text = tk.Text(log_frame, height=7, state="disabled", wrap="none")
        lsb = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=lsb.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")
        paned.add(log_frame, weight=1)

        ttk.Label(self, textvariable=self.status_var, relief="sunken", anchor="w",
                  padding=3).pack(fill="x", side="bottom")

    # ---- profiles ---------------------------------------------------------
    def _open_profile(self, name):
        """Load a profile's rules and switch the table to its own database."""
        prof_path, db_path = profile_paths(name)
        try:
            profile = load_profile(prof_path)
        except (OSError, json.JSONDecodeError) as exc:
            if self.store is not None:  # keep the profile that is already open
                messagebox.showerror("Profile error", f"Could not read {prof_path}:\n{exc}\n\n"
                                                      f"Staying on '{self.profile_name}'.")
                self.profile_var.set(self.profile_name)
                return
            messagebox.showerror("Profile error", f"Could not read {prof_path}:\n{exc}\n\n"
                                                  f"Using built-in defaults for this session.")
            profile = json.loads(json.dumps(DEFAULT_PROFILE))
        if self.store is not None:
            self.store.close()
        self.profile, self.profile_name = profile, name
        self.profile_path, self.db_path = prof_path, db_path
        self.store = JobStore(db_path)
        self.profile_var.set(name)
        self.title(f"{APP_TITLE} — {name}")
        for key, btn in self.track_buttons.items():
            btn.configure(text=profile[key].get("label", key))
        self.days_var.set(int(profile["ba"].get("published_within_days", 30)))
        self.profile_info.configure(text=f"Rules: {prof_path}")
        self._reload_rows()
        self._log(f"Opened profile '{name}'  •  data: {db_path}")

    def _on_profile_selected(self, _event=None):
        name = self.profile_var.get()
        if name == self.profile_name:
            return
        if self.worker and self.worker.is_alive():
            self.profile_var.set(self.profile_name)
            messagebox.showinfo("Profile", "Wait until the current search finishes.")
            return
        self._open_profile(name)

    def _new_profile(self):
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("Profile", "Wait until the current search finishes.")
            return
        name = simpledialog.askstring("New profile", "Name for the new profile:", parent=self)
        if name is None:
            return
        copy = messagebox.askyesnocancel(
            "New profile",
            f"Start from a copy of the rules in '{self.profile_name}'?\n\n"
            f"Yes = copy current rules\nNo = start from the built-in defaults\n\n"
            f"Either way the new profile gets its own empty job database.", parent=self)
        if copy is None:
            return
        try:
            name = create_profile(name, copy_from=self.profile_name if copy else None)
        except (ValueError, OSError) as exc:
            messagebox.showerror("New profile", str(exc), parent=self)
            return
        self.profile_names = list_profiles()
        self.profile_box.configure(values=self.profile_names)
        self._open_profile(name)
        self._log(f"Created profile '{name}'. Click 'Edit profile' to set its rules, "
                  f"then 'Reload profile' before running a search.")

    # ---- actions ----------------------------------------------------------
    def _set_busy(self, busy):
        self.run_btn.configure(state="disabled" if busy else "normal")
        self.stop_btn.configure(state="normal" if busy else "disabled")
        self.profile_box.configure(state="disabled" if busy else "readonly")
        self.new_profile_btn.configure(state="disabled" if busy else "normal")

    def _start(self):
        if self.worker and self.worker.is_alive():
            return
        try:
            days = max(1, min(100, int(self.days_var.get())))
        except (tk.TclError, ValueError):
            days = 30
        track = self.track_var.get()
        self.stop_event.clear()
        self._set_busy(True)
        self.progress.configure(value=0, maximum=1)
        self.worker = threading.Thread(target=self._run_guarded, daemon=True,
                                       args=(run_search, self.profile, self.db_path, track, days))
        self.worker.start()

    def _test_connection(self):
        if self.worker and self.worker.is_alive():
            return
        self.stop_event.clear()
        self._set_busy(True)
        self.worker = threading.Thread(target=self._run_guarded, daemon=True,
                                       args=(run_connection_test, self.profile))
        self.worker.start()

    def _run_guarded(self, func, *args):
        try:
            func(*args, self.msg_queue, self.stop_event)
        except Exception as exc:  # surface any unexpected error in the log
            self.msg_queue.put(("log", f"ERROR: {exc.__class__.__name__}: {exc}"))
            self.msg_queue.put(("done", None))

    def _stop(self):
        self.stop_event.set()
        self._log("Stopping…")

    def _edit_profile(self):
        if not os.path.exists(self.profile_path):
            load_profile(self.profile_path)
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.profile_path)  # noqa: opens in the default editor
            else:
                webbrowser.open("file://" + self.profile_path)
        except OSError as exc:
            messagebox.showerror("Edit profile", str(exc))

    def _reload_profile(self):
        try:
            self.profile = load_profile(self.profile_path)
            self._log(f"Profile '{self.profile_name}' reloaded. Click 'Rescore' to apply the new rules to saved jobs.")
        except (OSError, json.JSONDecodeError) as exc:
            messagebox.showerror("Profile error", f"Profile not reloaded:\n{exc}")

    def _rescore(self):
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("Rescore", "Wait until the current search finishes.")
            return
        track = self.track_var.get()
        n = self.store.rescore(track, Scorer(self.profile[track]))
        self._log(f"Rescored {n} saved jobs in {self.profile[track].get('label', track)}.")
        self._reload_rows()

    def _open_portals(self):
        PortalWindow(self, self.profile["track_b"])

    def _open_companies(self):
        CompanyWindow(self)

    def _export(self):
        rows = self._visible_jobs()
        if not rows:
            messagebox.showinfo("Export", "Nothing to export — the table is empty with the current filters.")
            return
        track = self.track_var.get()
        default = f"jobs_{self.profile_name}_{track}_{datetime.now():%Y-%m-%d}.xlsx"
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=default,
                                            initialdir=BASE_DIR, filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        try:
            export_to_excel(rows, path, self.profile[track].get("label", track))
        except (RuntimeError, OSError) as exc:
            messagebox.showerror("Export", str(exc))
            return
        self._log(f"Exported {len(rows)} jobs to {path}")

    # ---- queue / table ----------------------------------------------------
    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "progress":
                    done, total, text = payload
                    self.progress.configure(value=done, maximum=max(1, total))
                    self.status_var.set(text)
                elif kind == "done":
                    self._set_busy(False)
                    self._reload_rows()
        except queue.Empty:
            pass
        self.after(150, self._poll_queue)

    def _log(self, text):
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"{stamp}  {text}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _reload_rows(self):
        self.rows = self.store.load_track(self.track_var.get())
        self._refresh_table()

    def _visible_jobs(self):
        try:
            min_score = int(self.min_score_var.get() or 0)
        except ValueError:
            min_score = 0
        needle = self.filter_var.get().strip().lower()
        status_filter = self.status_filter_var.get()
        out = []
        for j in self.rows:
            if (j.get("score") or 0) < min_score:
                continue
            if status_filter == STATUS_FILTERS[0] and j["status"] in ("Rejected", "Hidden"):
                continue
            if status_filter in STATUSES and j["status"] != status_filter:
                continue
            if self.only_new_var.get() and not j.get("new"):
                continue
            if needle and needle not in " ".join(
                    [j["title"] or "", j["employer"] or "", j["city"] or "", j.get("description") or ""]).lower():
                continue
            out.append(j)
        key, desc = self.sort_state
        if key == "score":
            out.sort(key=lambda j: j.get("score") or 0, reverse=desc)
        else:
            out.sort(key=lambda j: str(j.get(key) or "").lower(), reverse=desc)
        return out

    def _refresh_table(self):
        selected = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        self.by_iid.clear()
        visible = self._visible_jobs()
        for job in visible:
            iid = job["id"]
            self.by_iid[iid] = job
            tags = ("muted",) if job["status"] in ("Rejected", "Hidden") else ()
            self.tree.insert("", "end", iid=iid, tags=tags,
                             values=[job.get(c[0]) if job.get(c[0]) is not None else "" for c in COLUMNS])
        if selected and selected[0] in self.by_iid:
            self.tree.selection_set(selected[0])
            self.tree.see(selected[0])
        new_n = sum(1 for j in self.rows if j.get("new"))
        self.status_var.set(f"{len(visible)} shown / {len(self.rows)} saved / {new_n} ★ new from last run"
                            f"  •  Profile: {self.profile_name}  •  DB: {self.db_path}")

    def _sort_by(self, key):
        cur_key, cur_desc = self.sort_state
        self.sort_state = (key, not cur_desc if key == cur_key else key == "score")
        self._refresh_table()

    def _selected_job(self):
        sel = self.tree.selection()
        return self.by_iid.get(sel[0]) if sel else None

    def _on_status_change(self, _event=None):
        job = self._selected_job()
        status = self.job_status_var.get()
        if not job or status not in STATUSES:
            return
        self.store.set_status(self.track_var.get(), job["id"], status)
        job["status"] = status
        self._refresh_table()

    def _on_select(self, _event=None):
        job = self._selected_job()
        if not job:
            return
        self.job_status_var.set(job["status"])
        t = self.detail
        t.configure(state="normal")
        t.delete("1.0", "end")
        t.insert("end", f"{job['title']}\n", "h")
        t.insert("end", f"{job['employer']} — {job['city']} — published {job['published']}\n")
        t.insert("end", f"Source: {job['sources']}   Status: {job['status']}   "
                        f"First seen: {(job.get('first_seen') or '')[:10]}\n")
        if job.get("beruf"):
            t.insert("end", f"Profession / tags: {job['beruf']}\n")
        t.insert("end", f"Found by: {', '.join(job.get('queries', []))}\n\n")
        t.insert("end", f"Score {job.get('score', 0)}\n", "h")
        for r in job.get("reasons", []):
            tag = "bad" if r.startswith("-") else ("good" if r.startswith("+") else "")
            t.insert("end", f"  {r}\n", tag)
        t.insert("end", f"\nSalary / pay: {job.get('pay_label') or 'unknown'}\n\n")
        desc = job.get("description") or "(Description not fetched — title score below threshold " \
                                          "or detail limit reached. Open the posting to read it.)"
        start = t.index("end-1c")
        t.insert("end", desc)
        for term in job.get("matched_terms", []):
            self._highlight(term, start)
        t.configure(state="disabled")

    def _highlight(self, pattern, start):
        try:
            rx = re.compile(pattern, re.I)
        except re.error:
            return
        text = self.detail.get(start, "end")
        for m in rx.finditer(text):
            if m.end() == m.start():
                continue
            self.detail.tag_add("hit", f"{start}+{m.start()}c", f"{start}+{m.end()}c")

    def _open_selected(self):
        job = self._selected_job()
        if job and job.get("url"):
            webbrowser.open(job["url"])

    def _open_external(self):
        job = self._selected_job()
        if job and job.get("external_url"):
            webbrowser.open(job["external_url"])
        elif job:
            messagebox.showinfo("External link", "This posting has no external link.")


EXPORT_COLUMNS = (
    ("score", "Score", 8), ("status", "Status", 11), ("new", "New", 6), ("title", "Title", 48),
    ("employer", "Employer", 28), ("city", "City", 18), ("published", "Published", 12),
    ("sources", "Source", 18), ("pay_label", "Salary / pay", 32), ("lang", "Lang", 6),
    ("flags", "Flags", 30), ("url", "Link", 14), ("reasons", "Score reasons", 70),
    ("first_seen", "First seen", 12),
)


def export_to_excel(rows, path, sheet_title):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError("Excel export needs openpyxl. Install it with:  pip install openpyxl") from exc

    wb = Workbook()
    ws = wb.active
    ws.title = re.sub(r"[\[\]:*?/\\]", "-", sheet_title)[:31] or "Jobs"
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for col, (_key, heading, width) in enumerate(EXPORT_COLUMNS, 1):
        cell = ws.cell(row=1, column=col, value=heading)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = width
    link_font = Font(color="0563C1", underline="single")
    for r, job in enumerate(rows, 2):
        for col, (key, _heading, _width) in enumerate(EXPORT_COLUMNS, 1):
            value = job.get(key)
            if key == "reasons":
                value = " | ".join(value or [])
            elif key == "first_seen":
                value = (value or "")[:10]
            elif key == "url":
                url = value or ""
                cell = ws.cell(row=r, column=col, value="Open" if url else "")
                if url:
                    cell.hyperlink = url
                    cell.font = link_font
                continue
            ws.cell(row=r, column=col, value=value if value is not None else "")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(EXPORT_COLUMNS))}{max(1, len(rows) + 1)}"
    wb.save(path)


class CompanyWindow(tk.Toplevel):
    """Edit the list of company career boards and test each one."""

    COLS = (("name", "Company", 180), ("ats", "ATS", 110), ("board", "Board ID", 170),
            ("tracks", "Tracks", 90), ("enabled", "On", 40))

    def __init__(self, master):
        super().__init__(master)
        self.title("Company career boards")
        self.geometry("760x640")
        try:
            self.companies = load_companies()
        except (OSError, json.JSONDecodeError) as exc:
            messagebox.showerror("Companies", f"Cannot read {COMPANIES_PATH}:\n{exc}", parent=self)
            self.companies = []
        self.test_queue = queue.Queue()

        frm = ttk.Frame(self, padding=10)
        frm.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(frm, columns=[c[0] for c in self.COLS], show="headings",
                                 selectmode="browse", height=10)
        for key, heading, width in self.COLS:
            self.tree.heading(key, text=heading)
            self.tree.column(key, width=width, anchor="w")
        self.tree.grid(row=0, column=0, columnspan=4, sticky="nsew")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        frm.rowconfigure(0, weight=1)
        frm.columnconfigure(1, weight=1)

        self.url_var = tk.StringVar()
        self.name_var = tk.StringVar()
        self.ats_var = tk.StringVar(value=ATS_TYPES[0])
        self.board_var = tk.StringVar()
        self.track_a_var = tk.BooleanVar(value=True)
        self.track_b_var = tk.BooleanVar(value=False)
        self.enabled_var = tk.BooleanVar(value=True)

        ttk.Label(frm, text="Careers page URL:").grid(row=1, column=0, sticky="w", pady=(10, 2))
        ttk.Entry(frm, textvariable=self.url_var).grid(row=1, column=1, columnspan=2, sticky="we", pady=(10, 2))
        ttk.Button(frm, text="Detect", command=self._detect).grid(row=1, column=3, sticky="w", padx=4, pady=(10, 2))
        ttk.Label(frm, text="Company name:").grid(row=2, column=0, sticky="w", pady=2)
        ttk.Entry(frm, textvariable=self.name_var).grid(row=2, column=1, columnspan=2, sticky="we", pady=2)
        ttk.Label(frm, text="ATS:").grid(row=3, column=0, sticky="w", pady=2)
        ats_box = ttk.Combobox(frm, textvariable=self.ats_var, values=ATS_TYPES, state="readonly", width=18)
        ats_box.grid(row=3, column=1, sticky="w", pady=2)
        ats_box.bind("<<ComboboxSelected>>", lambda _e: self._update_hint())
        ttk.Label(frm, text="Board ID:").grid(row=4, column=0, sticky="w", pady=2)
        ttk.Entry(frm, textvariable=self.board_var).grid(row=4, column=1, columnspan=2, sticky="we", pady=2)
        self.hint = ttk.Label(frm, foreground="#555")
        self.hint.grid(row=5, column=1, columnspan=3, sticky="w")
        checks = ttk.Frame(frm)
        checks.grid(row=6, column=1, columnspan=3, sticky="w", pady=4)
        ttk.Checkbutton(checks, text="Track A (jobs)", variable=self.track_a_var).pack(side="left")
        ttk.Checkbutton(checks, text="Track B (Ausbildung)", variable=self.track_b_var).pack(side="left", padx=10)
        ttk.Checkbutton(checks, text="Enabled", variable=self.enabled_var).pack(side="left", padx=10)

        btns = ttk.Frame(frm)
        btns.grid(row=7, column=0, columnspan=4, sticky="we", pady=8)
        ttk.Button(btns, text="Add new", command=self._add).pack(side="left")
        ttk.Button(btns, text="Update selected", command=self._update).pack(side="left", padx=4)
        ttk.Button(btns, text="Delete selected", command=self._delete).pack(side="left", padx=4)
        self.test_btn = ttk.Button(btns, text="Test", command=self._test)
        self.test_btn.pack(side="left", padx=12)
        ttk.Button(btns, text="Save & close", command=self._save_close).pack(side="right")

        self.result = tk.Text(frm, height=8, wrap="word", state="disabled")
        self.result.grid(row=8, column=0, columnspan=4, sticky="nsew")
        frm.rowconfigure(8, weight=1)

        self._fill_tree()
        self._update_hint()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # -- helpers --
    def _fill_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i, c in enumerate(self.companies):
            tracks = "+".join("A" if t == "track_a" else "B" for t in c.get("tracks", ["track_a"]))
            self.tree.insert("", "end", iid=str(i), values=(
                c.get("name", ""), c.get("ats", ""), c.get("board", ""), tracks,
                "yes" if c.get("enabled", True) else "no"))

    def _update_hint(self):
        self.hint.configure(text="Board ID is the <board> part of: " + ATS_HELP.get(self.ats_var.get(), ""))

    def _say(self, text):
        self.result.configure(state="normal")
        self.result.delete("1.0", "end")
        self.result.insert("end", text)
        self.result.configure(state="disabled")

    def _form(self):
        tracks = [t for t, v in (("track_a", self.track_a_var), ("track_b", self.track_b_var)) if v.get()]
        return {
            "name": self.name_var.get().strip() or self.board_var.get().strip(),
            "ats": self.ats_var.get(),
            "board": self.board_var.get().strip(),
            "tracks": tracks or ["track_a"],
            "enabled": self.enabled_var.get(),
        }

    def _selected_index(self):
        sel = self.tree.selection()
        return int(sel[0]) if sel else None

    # -- actions --
    def _detect(self):
        ats, board = parse_careers_url(self.url_var.get())
        if not ats:
            self._say("Could not recognise this URL. Supported: " + "; ".join(ATS_HELP.values())
                      + "\n\nTip: open a single job on the company's careers page — the job link "
                        "usually reveals which system they use.")
            return
        self.ats_var.set(ats)
        self.board_var.set(board)
        if not self.name_var.get().strip():
            self.name_var.set(board.replace("-", " ").title())
        self._update_hint()
        self._say(f"Detected {ats} board '{board}'. Click Test to check it, then Add new.")

    def _on_select(self, _event=None):
        idx = self._selected_index()
        if idx is None:
            return
        c = self.companies[idx]
        self.name_var.set(c.get("name", ""))
        self.ats_var.set(c.get("ats", ATS_TYPES[0]))
        self.board_var.set(c.get("board", ""))
        tracks = c.get("tracks", ["track_a"])
        self.track_a_var.set("track_a" in tracks)
        self.track_b_var.set("track_b" in tracks)
        self.enabled_var.set(c.get("enabled", True))
        self._update_hint()

    def _add(self):
        entry = self._form()
        if not entry["board"]:
            self._say("Enter a board ID first (or paste a careers URL and click Detect).")
            return
        if any(c.get("ats") == entry["ats"] and c.get("board") == entry["board"] for c in self.companies):
            self._say("This board is already in the list.")
            return
        self.companies.append(entry)
        self._fill_tree()
        self._say(f"Added {entry['name']}. Remember to click 'Save & close'.")

    def _update(self):
        idx = self._selected_index()
        if idx is None:
            self._say("Select a company in the list first.")
            return
        self.companies[idx] = self._form()
        self._fill_tree()
        self.tree.selection_set(str(idx))

    def _delete(self):
        idx = self._selected_index()
        if idx is None:
            return
        name = self.companies[idx].get("name", "")
        if messagebox.askyesno("Delete", f"Remove {name}?", parent=self):
            del self.companies[idx]
            self._fill_tree()

    def _test(self):
        company = self._form()
        if not company["board"]:
            self._say("Enter a board ID first.")
            return
        self.test_btn.configure(state="disabled")
        self._say(f"Testing {company['ats']}:{company['board']} …")
        loc_pattern = self.master.profile["companies"].get("location_regex") or "."

        def work():
            session = requests.Session()
            session.headers.update({"User-Agent": "Mozilla/5.0 JobHunter/1.0"})
            try:
                jobs, info = fetch_company_jobs(company, session)
                loc_rx = re.compile(loc_pattern, re.I)
                in_de = [j for j in jobs if not j["city"] or j["remote"] or loc_rx.search(j["city"])]
                lines = [f"OK — {info}, {len(in_de)} in Germany / remote / no location given."]
                for j in in_de[:8]:
                    lines.append(f"  • {j['title']} — {j['city'] or 'no location'}")
                if not jobs:
                    lines.append("The board exists but has no open postings right now.")
                self.test_queue.put("\n".join(lines))
            except RuntimeError as exc:
                self.test_queue.put(f"FAILED — {exc}\nCheck the ATS type and board ID. "
                                    f"Expected format: {ATS_HELP.get(company['ats'], '')}")
            except Exception as exc:
                self.test_queue.put(f"FAILED — {exc.__class__.__name__}: {exc}")

        threading.Thread(target=work, daemon=True).start()
        self.after(200, self._poll_test)

    def _poll_test(self):
        try:
            msg = self.test_queue.get_nowait()
        except queue.Empty:
            self.after(200, self._poll_test)
            return
        self._say(msg)
        self.test_btn.configure(state="normal")

    def _save_close(self):
        try:
            save_companies(self.companies)
        except OSError as exc:
            messagebox.showerror("Companies", f"Could not save:\n{exc}", parent=self)
            return
        self.master._log(f"Saved {len(self.companies)} companies to {COMPANIES_PATH}")
        self.destroy()

    def _on_close(self):
        try:
            saved = load_companies()
        except (OSError, json.JSONDecodeError):
            saved = None
        if saved != self.companies and messagebox.askyesno(
                "Unsaved changes", "Save changes to the company list?", parent=self):
            self._save_close()
            return
        self.destroy()


class PortalWindow(tk.Toplevel):
    """Opens prefilled site searches for Ausbildung portals that have no public API."""

    def __init__(self, master, track_cfg):
        super().__init__(master)
        self.title("Ausbildung portals")
        self.geometry("520x620")
        self.portals = track_cfg.get("portals", [])
        frm = ttk.Frame(self, padding=10)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Profession:").grid(row=0, column=0, sticky="w")
        self.prof_var = tk.StringVar(value=(track_cfg.get("queries") or [""])[0])
        ttk.Combobox(frm, textvariable=self.prof_var, values=track_cfg.get("queries", []),
                     width=48).grid(row=0, column=1, sticky="we", pady=2)
        ttk.Label(frm, text="City (optional):").grid(row=1, column=0, sticky="w")
        self.city_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.city_var, width=30).grid(row=1, column=1, sticky="w", pady=2)
        ttk.Label(frm, text="Opens a web search restricted to each portal, so it never breaks "
                            "when a portal changes its site.", wraplength=480,
                  foreground="#555").grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 8))

        lst = ttk.Frame(frm)
        lst.grid(row=3, column=0, columnspan=2, sticky="nsew")
        frm.rowconfigure(3, weight=1)
        frm.columnconfigure(1, weight=1)
        for i, p in enumerate(self.portals):
            ttk.Label(lst, text=p["name"]).grid(row=i, column=0, sticky="w", pady=1)
            ttk.Label(lst, text=p["domain"], foreground="#555").grid(row=i, column=1, sticky="w", padx=8)
            ttk.Button(lst, text="Open", command=lambda p=p: self._open(p)).grid(row=i, column=2, pady=1)
        ttk.Button(frm, text="Open all", command=self._open_all).grid(row=4, column=0, columnspan=2, pady=8)

    def _url(self, portal):
        parts = [f"site:{portal['domain']}", f"\"{self.prof_var.get().strip()}\""]
        if self.city_var.get().strip():
            parts.append(self.city_var.get().strip())
        parts.append("Ausbildung")
        return "https://www.google.com/search?q=" + urllib.parse.quote_plus(" ".join(parts))

    def _open(self, portal):
        webbrowser.open(self._url(portal))

    def _open_all(self):
        if len(self.portals) > 6 and not messagebox.askyesno(
                "Open all", f"Open {len(self.portals)} browser tabs?", parent=self):
            return
        for p in self.portals:
            webbrowser.open(self._url(p))
            time.sleep(0.3)


def import_jobs(profile_name, track_key, path):
    """Score and save jobs gathered elsewhere (e.g. by browsing LinkedIn/XING). Returns (new, duplicates).
    Everything is validated before the database is opened."""
    if profile_name not in list_profiles():
        raise ValueError(f"Unknown profile '{profile_name}'. Existing: {', '.join(list_profiles())}")
    if track_key not in ("track_a", "track_b"):
        raise ValueError("--track must be track_a or track_b")
    try:
        with open(path, encoding="utf-8") as f:
            items = json.load(f)
    except (OSError, ValueError) as exc:
        raise ValueError(f"Cannot read {path}: {exc}") from exc
    if not isinstance(items, list):
        raise ValueError("Import file must be a JSON list of jobs")
    for i, item in enumerate(items):
        missing = [k for k in ("id", "title", "url") if not isinstance(item, dict) or not str(item.get(k) or "").strip()]
        if missing:
            raise ValueError(f"Job #{i + 1} is missing: {', '.join(missing)}")
    prof_path, db_path = profile_paths(profile_name)
    profile = load_profile(prof_path)
    scorer = Scorer(profile[track_key])
    jobs = unique_jobs([sources_extra.make_job(**{"source": "Manual import", **item}) for item in items])
    for job in jobs:
        scorer.full_score(job)
        add_source_flags(job)
    store = JobStore(db_path)
    try:
        run_id = store.start_run(track_key)
        new, dup = store.save_results(track_key, run_id, jobs)
        store.finish_run(run_id, len(jobs), new)
    finally:
        store.close()
    return new, dup


def main(argv):
    if "--import" not in argv:
        App().mainloop()
        return 0
    import argparse
    parser = argparse.ArgumentParser(description="Import jobs from a JSON file into a profile")
    parser.add_argument("--import", dest="path", required=True)
    parser.add_argument("--profile", required=True)
    parser.add_argument("--track", default="track_a")
    args = parser.parse_args(argv)
    try:
        new, dup = import_jobs(args.profile, args.track, args.path)
    except ValueError as exc:
        print(f"Import failed: {exc}", file=sys.stderr)
        return 1
    print(f"Imported: {new} new, {dup} cross-source duplicates (jobs already in the list were updated)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))