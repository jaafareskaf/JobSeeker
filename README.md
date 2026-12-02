# JobSeeker

A desktop tool for a job search in Germany. It collects postings from several sources into one list, removes duplicates, and scores each job with rules you can read and edit. I built it for my own search while applying from abroad.

## What it searches

- **Bundesagentur für Arbeit** job board (public API) and the **Arbeitnow** feed
- **Company career pages** on Greenhouse, Lever, Ashby, Personio, Recruitee and SmartRecruiters (list in `job_hunter_companies.json`)
- **LinkedIn and Indeed** searches through [JobSpy](https://github.com/speedyapply/JobSpy)
- **Adzuna** and **Jooble** APIs (free keys)
- **Job-alert emails** from LinkedIn, Indeed, XING and StepStone, read from a Gmail inbox (read-only IMAP)
- **Manual import** of a JSON list, for sites that need a login

Two tracks: **Track A** for qualified jobs (Blue Card / §18b / §19c routes) and **Track B** for Ausbildung (§16a).

## How scoring works

Each profile (`profiles/<name>/profile.json`) holds plain rules: title patterns, skills, language requirements, locations, and the salary thresholds for visa routes. Every job is shown with its score **and the reasons behind it**, so you can see why a job ranked where it did and change the rules.

Results are saved per profile in SQLite with a status per job (New, Saved, Applied, Interview, …), so a new run shows what's new and keeps what you already sorted.

## Run it

Python 3.11+.

```
pip install requests openpyxl python-jobspy
python Job_hunter.py
```

`python-jobspy` is only needed for LinkedIn/Indeed, `openpyxl` only for Excel export. Start from `profiles/default/` and copy it to `profiles/<your-name>/`.

Import a JSON file of jobs into a profile from the command line:

```
python Job_hunter.py --import jobs.json --profile <name> [--track track_a]
```

## Keys (optional)

Sources that need keys read them from `profiles/<name>/secrets.json`, which is git-ignored. Leave out anything you don't use:

```json
{
  "adzuna": {"app_id": "...", "app_key": "..."},
  "jooble": {"key": "..."},
  "gmail": {"address": "alerts@example.com", "app_password": "..."}
}
```

Use a separate Gmail address for job alerts and a Gmail app password, not your main account password.

## Tests

```
python -m pytest tests -q
```

## Notes

- Scraping LinkedIn and Indeed is subject to their terms; keep request volumes low (the default waits between requests).
- Glassdoor and Google Jobs are off by default; they often block automated requests.
