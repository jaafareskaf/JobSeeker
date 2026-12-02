import json
import queue
import sqlite3
import threading

import Job_hunter as jh
import sources_extra
from sources_extra import make_job


def _profile():
    p = jh.merge_defaults({}, json.loads(json.dumps(jh.DEFAULT_PROFILE)))
    for key in ("ba", "arbeitnow", "companies"):
        p[key]["enabled"] = False
    return p


def test_run_search_saves_jobspy_jobs_once(tmp_path, monkeypatch):
    job = make_job(id="LI:4012345678", source="LinkedIn", title="Data Analyst", queries=["a"])
    twin = make_job(id="LI:4012345678", source="LinkedIn", title="Data Analyst", queries=["b"])
    monkeypatch.setattr(sources_extra, "collect_jobspy", lambda *a, **k: [job, twin])
    db = tmp_path / "jobs.db"
    q = queue.Queue()
    jh.run_search(_profile(), str(db), "track_a", 7, q, threading.Event())
    rows = sqlite3.connect(db).execute("SELECT id, queries, score FROM jobs").fetchall()
    assert len(rows) == 1 and rows[0][0] == "LI:4012345678"
    assert json.loads(rows[0][1]) == ["a", "b"] and rows[0][2] is not None
    logs = []
    while not q.empty():
        kind, text = q.get()
        if kind == "log":
            logs.append(text)
    assert any("Adzuna: no key" in line for line in logs)  # no secrets.json -> skipped, run still finishes
    assert any(line.startswith("Done:") for line in logs)


def test_fix2_crashing_source_does_not_lose_the_run(tmp_path, monkeypatch):
    def boom(*a, **k):
        raise ImportError("No module named 'jobspy'")
    monkeypatch.setattr(sources_extra, "collect_jobspy", boom)
    monkeypatch.setattr(sources_extra, "collect_jooble",
                        lambda *a, **k: [make_job(id="JB:1", source="Jooble", title="Data Analyst")])
    db = tmp_path / "jobs.db"
    q = queue.Queue()
    jh.run_search(_profile(), str(db), "track_a", 7, q, threading.Event())
    assert sqlite3.connect(db).execute("SELECT id FROM jobs").fetchall() == [("JB:1",)]


def test_fix4_later_sparse_sighting_keeps_stored_fields(tmp_path):
    store = jh.JobStore(str(tmp_path / "jobs.db"))
    full = make_job(id="LI:1", source="LinkedIn", title="Data Analyst", employer="DeepL", city="Köln",
                    published="2026-11-30", external_url="https://deepl.com/x", description="text")
    sparse = make_job(id="LI:1", source="LinkedIn", title="Data Analyst")
    store.save_results("track_a", store.start_run("track_a"), [full])
    store.save_results("track_a", store.start_run("track_a"), [sparse])
    row = store.conn.execute("SELECT employer, city, published, external_url, description FROM jobs").fetchone()
    assert tuple(row) == ("DeepL", "Köln", "2026-11-30", "https://deepl.com/x", "text")


def test_fix5_jobspy_queries_are_per_track(tmp_path, monkeypatch):
    seen = []
    monkeypatch.setattr(sources_extra, "collect_jobspy", lambda cfg, queries, *a, **k: seen.append(queries) or [])
    p = _profile()
    p["track_a"]["jobspy_queries"] = ["AI Operations"]
    p["track_b"]["queries"] = ["Fachinformatiker"]
    jh.run_search(p, str(tmp_path / "jobs.db"), "track_b", 7, queue.Queue(), threading.Event())
    jh.run_search(p, str(tmp_path / "jobs.db"), "track_a", 7, queue.Queue(), threading.Event())
    assert seen == [["Fachinformatiker"], ["AI Operations"]]


def test_fix7_jaafar_ai_ops_pattern_matches():
    path = jh.os.path.join(jh.PROFILES_DIR, "Jaafar", "profile.json")
    if not jh.os.path.exists(path):
        import pytest
        pytest.skip("personal profile not in the public copy")
    prof = jh.load_profile(path)
    assert jh.Scorer(prof["track_a"]).title_score({"title": "AI Ops Lead", "beruf": ""})[0] >= 30
    assert "queries" not in prof["jobspy"]  # per-track jobspy_queries now
