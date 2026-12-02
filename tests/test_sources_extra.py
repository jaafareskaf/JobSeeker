import queue
import threading

import pandas as pd

from sources_extra import collect_jobspy, job_id_from_url


def test_ids():
    assert job_id_from_url("https://www.linkedin.com/comm/jobs/view/4012345678/?trk=x") == "LI:4012345678"
    assert job_id_from_url("https://de.linkedin.com/jobs/view/ai-ops-lead-at-acme-4012345678") == "LI:4012345678"
    assert job_id_from_url("https://de.indeed.com/viewjob?jk=a1b2c3d4e5f6&from=x") == "IN:a1b2c3d4e5f6"
    assert job_id_from_url("https://www.xing.com/jobs/berlin-localization-manager-123456789") == "XI:123456789"
    assert job_id_from_url(
        "https://www.stepstone.de/stellenangebote--Data-Analyst-Berlin-Acme--98765432-inline.html") == "SS:98765432"
    assert job_id_from_url("https://example.com/careers/1") is None


def _cfg():
    return {"sites": ["linkedin"], "results_per_query": 5, "request_delay_seconds": 0}


def test_jobspy_maps_rows_and_nan():
    df = pd.DataFrame([{"id": "li-4012345678", "site": "linkedin",
                        "job_url": "https://www.linkedin.com/jobs/view/4012345678",
                        "job_url_direct": None, "title": "AI Operations Lead", "company": float("nan"),
                        "location": "Berlin, BE, DE", "date_posted": pd.Timestamp("2026-11-28"),
                        "is_remote": False, "description": float("nan")}])
    jobs = collect_jobspy(_cfg(), ["AI Operations"], 14, lambda j: True, print, queue.Queue(),
                          threading.Event(), scrape=lambda **kw: df)
    j = jobs[0]
    assert j["id"] == "LI:4012345678" and j["source"] == "LinkedIn"
    assert j["employer"] == "" and j["description"] == "" and j["published"] == "2026-11-28"
    assert j["queries"] == ["AI Operations"]


def test_jobspy_query_error_is_logged_not_raised():
    logs = []

    def boom(**kw):
        raise RuntimeError("429")

    assert collect_jobspy(_cfg(), ["x", "y"], 7, lambda j: True, logs.append, queue.Queue(),
                          threading.Event(), scrape=boom) == []
    assert sum("429" in line for line in logs) == 2


def test_jobspy_merges_queries_and_applies_keep():
    df = pd.DataFrame([
        {"id": "in-abc", "site": "indeed", "job_url": "https://de.indeed.com/viewjob?jk=0a1b2c3d4e5f6789",
         "title": "Localization PM", "company": "Acme", "location": "Köln", "date_posted": None,
         "is_remote": True, "description": "text"},
        {"id": "in-def", "site": "indeed", "job_url": "https://de.indeed.com/viewjob?jk=9f8e7d6c5b4a3210",
         "title": "Werkstudent", "company": "Acme", "location": "Köln", "date_posted": None,
         "is_remote": False, "description": ""},
    ])
    jobs = collect_jobspy(_cfg(), ["a", "b"], 7, lambda j: "Werkstudent" not in j["title"], print,
                          queue.Queue(), threading.Event(), scrape=lambda **kw: df)
    assert [j["id"] for j in jobs] == ["IN:0a1b2c3d4e5f6789"]
    assert jobs[0]["queries"] == ["a", "b"] and jobs[0]["remote"] is True and jobs[0]["source"] == "Indeed"


# ---- Task 3: secrets, Adzuna, Jooble -------------------------------------
from sources_extra import collect_adzuna, collect_jooble, load_secrets  # noqa: E402


class _Resp:
    def __init__(self, payload, status=200):
        self.payload, self.status_code, self.text = payload, status, str(payload)

    def json(self):
        return self.payload


def _run(fn, secrets, fake, **kw):
    logs = []
    jobs = fn({"pages_per_query": 1}, secrets, ["Data Analyst"], 7, lambda j: True, logs.append,
              queue.Queue(), threading.Event(), **{kw.pop("name"): fake})
    return jobs, logs


def test_load_secrets_missing_and_bad(tmp_path):
    logs = []
    assert load_secrets(str(tmp_path), logs.append) == {} and logs == []
    (tmp_path / "secrets.json").write_text("{bad", encoding="utf-8")
    assert load_secrets(str(tmp_path), logs.append) == {} and len(logs) == 1


def test_adzuna_without_key_skips():
    jobs, logs = _run(collect_adzuna, {}, None, name="get")
    assert jobs == [] and any("Adzuna: no key" in line for line in logs)


def test_adzuna_maps():
    payload = {"results": [{"id": "42", "title": "<strong>Data</strong> Analyst",
                            "company": {"display_name": "Acme GmbH"},
                            "location": {"display_name": "Berlin"}, "created": "2026-11-30T10:00:00Z",
                            "redirect_url": "https://www.adzuna.de/land/ad/42", "description": "Python, SQL"}]}
    jobs, _ = _run(collect_adzuna, {"adzuna": {"app_id": "i", "app_key": "k"}},
                   lambda url, params=None, timeout=None: _Resp(payload), name="get")
    j = jobs[0]
    assert (j["id"], j["source"], j["published"], j["employer"], j["title"]) == \
        ("AZ:42", "Adzuna", "2026-11-30", "Acme GmbH", "Data Analyst")


def test_jooble_maps_and_drops_old():
    payload = {"jobs": [
        {"id": 7, "title": "Localization PM", "company": "Acme", "location": "Köln",
         "updated": "2099-01-01T00:00:00.0000000", "link": "https://jooble.org/desc/7", "snippet": "<b>Arabic</b> team"},
        {"id": 8, "title": "Old job", "company": "Acme", "location": "Köln",
         "updated": "2020-01-01T00:00:00.0000000", "link": "https://jooble.org/desc/8", "snippet": ""},
    ]}
    jobs, _ = _run(collect_jooble, {"jooble": {"key": "k"}},
                   lambda url, json=None, timeout=None: _Resp(payload), name="post")
    assert [j["id"] for j in jobs] == ["JB:7"] and jobs[0]["description"] == "Arabic team"


# ---- Task 4: Gmail alert emails ------------------------------------------
import os  # noqa: E402
from email.message import EmailMessage  # noqa: E402

from sources_extra import collect_email_alerts, parse_alert_html  # noqa: E402

FIX = os.path.join(os.path.dirname(__file__), "fixtures")


def _fixture(name):
    with open(os.path.join(FIX, name), encoding="utf-8") as f:
        return f.read()


def test_linkedin_alert_parsed():
    jobs = parse_alert_html(_fixture("linkedin_alert.html"), "linkedin.com")
    assert [(j["id"], j["title"], j["source"]) for j in jobs] == [
        ("LI:4011111111", "AI Operations Manager", "LinkedIn"),
        ("LI:4022222222", "Localization Project Manager", "LinkedIn")]
    assert jobs[0]["url"] == "https://www.linkedin.com/comm/jobs/view/4011111111/"
    assert jobs[0]["queries"] == ["email alert"]


def test_same_id_as_jobspy():
    assert parse_alert_html(_fixture("linkedin_alert.html"), "linkedin.com")[0]["id"] == \
        job_id_from_url("https://de.linkedin.com/jobs/view/ai-operations-manager-at-deepl-4011111111")


def test_indeed_alert_parsed():
    jobs = parse_alert_html(_fixture("indeed_alert.html"), "indeed.com")
    assert [(j["id"], j["title"]) for j in jobs] == [("IN:0a1b2c3d4e5f6789", "Data Analyst (m/w/d)")]


def test_alert_without_job_links():
    assert parse_alert_html("<a href='https://click.stepstone.de/abc'>Job</a>", "stepstone.de") == []
    assert parse_alert_html("", "xing.com") == []


class _FakeImap:
    def __init__(self, messages):
        self.messages, self.calls = messages, []

    def __getattr__(self, name):  # any unexpected IMAP command is recorded
        def call(*args, **kw):
            self.calls.append((name, args, kw))
            return "OK", [b""]
        return call

    def login(self, user, pw):
        self.calls.append(("login", (user,), {}))
        return "OK", [b""]

    def select(self, mailbox="INBOX", readonly=False):
        self.calls.append(("select", (mailbox,), {"readonly": readonly}))
        return "OK", [b"2"]

    def search(self, charset, *criteria):
        self.calls.append(("search", criteria, {}))
        return "OK", [b" ".join(str(i).encode() for i in range(1, len(self.messages) + 1))]

    def fetch(self, num, parts):
        self.calls.append(("fetch", (num, parts), {}))
        return "OK", [(b"1 (RFC822 {1})", self.messages[int(num) - 1])]


def _mail(sender, html_body, charset="utf-8"):
    m = EmailMessage()
    m["From"], m["Subject"] = sender, "Jobs"
    m.set_content("plain")
    m.add_alternative(html_body, subtype="html", charset=charset)
    return m.as_bytes()


_GMAIL = {"gmail": {"address": "alerts@example.com", "app_password": "x"}}


def test_email_collector_skips_without_secrets():
    logs = []
    assert collect_email_alerts({"sender_domains": ["linkedin.com"]}, {}, 7, lambda j: True, logs.append,
                                queue.Queue(), threading.Event()) == []
    assert len(logs) == 1


def test_email_collector_readonly_and_filters_senders():
    fake = _FakeImap([_mail("LinkedIn <jobalerts-noreply@linkedin.com>", _fixture("linkedin_alert.html")),
                      _mail("Shop <news@shop.example>", _fixture("linkedin_alert.html")),
                      _mail("Indeed <alert@indeed.com>", _fixture("indeed_alert.html"), charset="latin-1")])
    jobs = collect_email_alerts({"sender_domains": ["linkedin.com", "indeed.com"]}, _GMAIL, 7, lambda j: True,
                                print, queue.Queue(), threading.Event(), imap_factory=lambda host, timeout=None: fake)
    assert sorted(j["id"] for j in jobs) == ["IN:0a1b2c3d4e5f6789", "LI:4011111111", "LI:4022222222"]
    assert ("select", ("INBOX",), {"readonly": True}) in fake.calls
    assert not [c for c in fake.calls if c[0] in ("store", "expunge", "copy", "move", "uid")]


# ---- Final review fixes ---------------------------------------------------
import requests  # noqa: E402


def test_fix1_api_keys_not_logged():
    def leak(url, params=None, timeout=None):
        raise requests.ConnectionError(f"Max retries exceeded with url: {url}?app_id=ID123&app_key=SECRETKEY")
    _jobs, logs = _run(collect_adzuna, {"adzuna": {"app_id": "ID123", "app_key": "SECRETKEY"}}, leak, name="get")

    def leak2(url, json=None, timeout=None):
        raise requests.ConnectionError(f"Max retries exceeded with url: {url}")
    _jobs2, logs2 = _run(collect_jooble, {"jooble": {"key": "JOOBLESECRET"}}, leak2, name="post")
    text = "\n".join(logs + logs2)
    assert "SECRETKEY" not in text and "ID123" not in text and "JOOBLESECRET" not in text
    assert "ConnectionError" in text


def test_fix2_wrong_secrets_shape_skips_with_log():
    for fn, name, secrets in ((collect_jooble, "post", {"jooble": "KEY"}),
                              (collect_adzuna, "get", {"adzuna": ["x"]})):
        jobs, logs = _run(fn, secrets, None, name=name)
        assert jobs == [] and logs
    logs = []
    assert collect_email_alerts({}, {"gmail": "x"}, 7, lambda j: True, logs.append, queue.Queue(),
                                threading.Event()) == [] and logs


def test_fix3_bad_charset_does_not_abort_other_mails():
    bad = _mail("LinkedIn <jobalerts-noreply@linkedin.com>", _fixture("linkedin_alert.html")).replace(
        b'charset="utf-8"', b'charset="unknown-8bit"')
    fake = _FakeImap([bad, _mail("Indeed <alert@indeed.com>", _fixture("indeed_alert.html"))])
    jobs = collect_email_alerts({"sender_domains": ["linkedin.com", "indeed.com"]}, _GMAIL, 7, lambda j: True,
                                print, queue.Queue(), threading.Event(), imap_factory=lambda host, timeout=None: fake)
    assert "IN:0a1b2c3d4e5f6789" in [j["id"] for j in jobs]
    assert any(c[0] == "logout" for c in fake.calls)


def test_fix6_jobspy_site_errors_logged():
    df = pd.DataFrame([])
    df.attrs["errors"] = {"linkedin": "response status code 429"}
    logs = []
    collect_jobspy(_cfg(), ["x"], 7, lambda j: True, logs.append, queue.Queue(), threading.Event(),
                   scrape=lambda **kw: df)
    assert any("linkedin" in line and "429" in line for line in logs)


def test_fix8_imap_has_timeout():
    seen = {}

    def factory(host, timeout=None):
        seen["timeout"] = timeout
        return _FakeImap([])
    collect_email_alerts({}, _GMAIL, 7, lambda j: True, print, queue.Queue(), threading.Event(), imap_factory=factory)
    assert seen["timeout"] == 30
