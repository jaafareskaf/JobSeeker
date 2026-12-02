import json
import os
import sqlite3
import subprocess
import sys

import pytest

import Job_hunter as jh

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


@pytest.fixture
def profiles(tmp_path, monkeypatch):
    monkeypatch.setattr(jh, "PROFILES_DIR", str(tmp_path))
    jh.create_profile("Tester")
    return tmp_path


def _write(tmp_path, items):
    path = tmp_path / "found.json"
    path.write_text(json.dumps(items), encoding="utf-8")
    return str(path)


JOBS = [{"id": "LI:4011111111", "source": "LinkedIn", "title": "Data Analyst", "employer": "Acme",
         "url": "https://www.linkedin.com/jobs/view/4011111111", "description": "Python, SQL, Arabic"},
        {"id": "XI:123456789", "source": "XING", "title": "Localization Manager",
         "url": "https://www.xing.com/jobs/x-123456789"}]


def test_import_scores_and_saves(profiles):
    assert jh.import_jobs("Tester", "track_a", _write(profiles, JOBS)) == (2, 0)
    rows = sqlite3.connect(profiles / "Tester" / "jobs.db").execute("SELECT id, score FROM jobs").fetchall()
    assert len(rows) == 2 and all(score is not None for _id, score in rows)


def test_import_rejects_missing_fields(profiles):
    with pytest.raises(ValueError, match="url"):
        jh.import_jobs("Tester", "track_a", _write(profiles, [{"id": "LI:1", "title": "x"}]))
    assert not (profiles / "Tester" / "jobs.db").exists()


def test_import_unknown_profile_and_track(profiles):
    with pytest.raises(ValueError):
        jh.import_jobs("Nobody", "track_a", _write(profiles, JOBS))
    with pytest.raises(ValueError):
        jh.import_jobs("Tester", "track_z", _write(profiles, JOBS))


def test_cli_error_exits_1(tmp_path):
    r = subprocess.run([sys.executable, os.path.join(ROOT, "Job_hunter.py"), "--import", str(tmp_path / "nope.json"),
                        "--profile", "__no_such_profile__"], capture_output=True, text=True, timeout=60)
    assert r.returncode == 1 and r.stderr.strip()
