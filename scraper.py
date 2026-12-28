import hashlib
import json
import os
import re
from datetime import datetime, timezone

import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from flask import Flask, jsonify, request, render_template, send_file
from jobspy import scrape_jobs

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

app = Flask(__name__)

_DIR = os.path.dirname(os.path.abspath(__file__))
_PROFILE_PATH = os.path.join(_DIR, "user_profile.json")
_CREDS_PATH = os.path.join(_DIR, "credentials.json")
_EXCEL_PATH = os.path.join(_DIR, "job_openings.xlsx")
_EXCEL_COLUMNS = [
    ("Job Title", "title"),
    ("Company", "company"),
    ("Location", "location"),
    ("Job URL", "url"),
    ("Date Posted", "date_posted"),
    ("Source", "source"),
    ("Job Type", "job_type"),
    ("Remote", "is_remote"),
    ("Salary Min", "salary_min"),
    ("Salary Max", "salary_max"),
    ("Resume Match (%)", "resume_match_percent"),
    ("Description", "description"),
]

with open(_PROFILE_PATH, "r", encoding="utf-8") as _f:
    USER_PROFILE = json.load(_f)

_CREDS: dict = {}
if os.path.exists(_CREDS_PATH):
    with open(_CREDS_PATH, "r", encoding="utf-8") as _f:
        _CREDS = json.load(_f)

_RESUME_TEXT = ""
_resume_filename = USER_PROFILE.get("resume_file", "")
if _resume_filename:
    _resume_path = os.path.join(_DIR, _resume_filename)
    if os.path.exists(_resume_path):
        with open(_resume_path, "r", encoding="utf-8") as _f:
            _RESUME_TEXT = _f.read().lower()
    else:
        print(f"[Init] Resume file not found: {_resume_filename}")

_SKILLS = [str(value).lower() for value in USER_PROFILE.get("skills", [])]
_KEYWORDS = [str(value).lower() for value in USER_PROFILE.get("keywords", [])]
_DOMAIN_KEYWORDS = [str(value).lower() for value in USER_PROFILE.get("domain_keywords", [])]
_TITLES = [str(value).lower() for value in USER_PROFILE.get("preferred_titles", [])]
_EXCLUDE = [str(value).lower() for value in USER_PROFILE.get("exclude_keywords", [])]
_RESUME_TERMS = list(dict.fromkeys(
    skill for skill in _SKILLS if skill in _RESUME_TEXT
))
_MATCH_TERMS = list(dict.fromkeys(_RESUME_TERMS + _KEYWORDS))
_MIN_MATCH_PERCENT = float(USER_PROFILE.get("min_match_percent", 35))

_FRONTEND_URL = os.getenv("FRONTEND_URL", "").rstrip("/")
_SCRAPER_API_KEY = os.getenv("SCRAPER_API_KEY", "")
_SCRAPER_USER_ID = os.getenv("SCRAPER_USER_ID", "")


def _job_hash(job: dict) -> str:
    raw = (
        f"{job.get('title', '').strip().lower()}|"
        f"{job.get('company', '').strip().lower()}|{job.get('url', '')}"
    )
    return hashlib.sha256(raw.encode()).hexdigest()


def _row_value(row, key: str, default=""):
    value = row.get(key, default)
    return default if value is None or pd.isna(value) else value


def compute_resume_match(job: dict) -> float:
    """Score a job against skills supported by the resume and saved keywords."""
    text = f"{job.get('title', '')} {job.get('description', '')}".lower()
    title = str(job.get("title", "")).lower()
    matched_terms = sum(1 for term in _MATCH_TERMS if term in text)
    term_score = (matched_terms / max(len(_MATCH_TERMS), 1)) * 70
    title_score = 30 if any(value in title for value in _TITLES) else 0
    penalty = sum(10 for keyword in _EXCLUDE if keyword in text)
    return round(max(min(term_score + title_score - penalty, 100), 0), 1)


def _is_best_fit(job: dict, min_score: float) -> bool:
    text = f"{job.get('title', '')} {job.get('description', '')}".lower()
    title = str(job.get("title", "")).lower()
    matched_terms = [term for term in _MATCH_TERMS if term in text]
    title_match = any(value in title for value in _TITLES)
    keyword_match = any(value in text for value in _KEYWORDS)
    domain_match = any(
        re.search(rf"\b{re.escape(term)}\b", text) is not None if len(term) <= 3
        else term in text
        for term in _DOMAIN_KEYWORDS
    )
    return (
        domain_match
        and len(matched_terms) >= 2
        and (title_match or keyword_match)
        and job["resume_match_percent"] >= min_score
    )


def _extract_skills(job: dict) -> list:
    text = f"{job.get('title', '')} {job.get('description', '')}".lower()
    return [skill for skill in _SKILLS if skill in text]


def _write_jobs_excel(jobs: list) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Job Openings"
    worksheet.append([label for label, _ in _EXCEL_COLUMNS])

    for job in jobs:
        worksheet.append([job.get(key, "") for _, key in _EXCEL_COLUMNS])
        url_cell = worksheet.cell(row=worksheet.max_row, column=4)
        if isinstance(url_cell.value, str) and url_cell.value.startswith(("http://", "https://")):
            url_cell.hyperlink = url_cell.value
            url_cell.style = "Hyperlink"

    header_fill = PatternFill(fill_type="solid", fgColor="1E293B")
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for column, width in {
        "A": 32, "B": 24, "C": 24, "D": 55, "E": 18, "F": 14,
        "G": 22, "H": 12, "I": 16, "J": 16, "K": 20, "L": 80,
    }.items():
        worksheet.column_dimensions[column].width = width

    workbook.save(_EXCEL_PATH)


def _sync_to_frontend(jobs_list: list, cycle_id: str) -> dict:
    if not _FRONTEND_URL or not _SCRAPER_API_KEY or not _SCRAPER_USER_ID:
        print("[Sync] Skipped — frontend sync settings are not configured")
        return {"skipped": True}

    payload = [
        {
            "title": job.get("title", ""),
            "company": job.get("company", ""),
            "location": job.get("location", ""),
            "is_remote": job.get("is_remote", False),
            "url": job.get("url", ""),
            "source": "linkedin",
            "description": job.get("description", ""),
            "date_posted": job.get("date_posted") or None,
            "skills": _extract_skills(job),
            "match_score": job.get("resume_match_percent", 0),
            "hash": _job_hash(job),
        }
        for job in jobs_list
        if job.get("title")
    ]
    if not payload:
        return {"skipped": True, "reason": "no valid jobs"}

    try:
        response = requests.post(
            f"{_FRONTEND_URL}/api/jobs/ingest",
            json={"jobs": payload, "userId": _SCRAPER_USER_ID, "cycleId": cycle_id},
            headers={
                "Authorization": f"Bearer {_SCRAPER_API_KEY}",
                "Content-Type": "application/json",
            },
            timeout=30,
        )
        result = response.json() if response.ok else {"error": response.text[:200]}
        print(f"[Sync] {'OK' if response.ok else 'FAILED'} — {result}")
        return result
    except Exception as exc:
        print(f"[Sync] Exception: {exc}")
        return {"error": str(exc)}


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/scrape", methods=["POST"])
def scrape():
    data = request.get_json(silent=True) or {}
    keywords = data.get("keywords", "QA Engineer OR Test Automation Engineer OR SDET")
    location = data.get("location", "Noida, India")
    num_jobs = int(data.get("num_jobs", 100))
    hours_old = int(data.get("hours_old", 168))
    min_score = max(
        float(data.get("min_match_percent", _MIN_MATCH_PERCENT)),
        _MIN_MATCH_PERCENT,
    )

    linkedin_credentials = _CREDS.get("linkedin", {})
    kwargs = {
        "site_name": ["linkedin"],
        "search_term": keywords,
        "location": location,
        "results_wanted": num_jobs,
        "hours_old": hours_old,
        "linkedin_fetch_description": True,
        "verbose": 0,
    }
    if linkedin_credentials.get("username") and linkedin_credentials.get("password"):
        kwargs["linkedin_username"] = linkedin_credentials["username"]
        kwargs["linkedin_password"] = linkedin_credentials["password"]

    try:
        frame = scrape_jobs(**kwargs)
    except Exception as exc:
        return jsonify({"error": f"LinkedIn scraping failed: {exc}"}), 502

    all_jobs = []
    if frame is not None and not frame.empty:
        frame = frame.where(pd.notnull(frame), None)
        for _, row in frame.iterrows():
            all_jobs.append({
                "source": "linkedin",
                "title": str(_row_value(row, "title")),
                "company": str(_row_value(row, "company")),
                "location": str(_row_value(row, "location")),
                "url": str(_row_value(row, "job_url")),
                "description": str(_row_value(row, "description"))[:3000],
                "job_type": str(_row_value(row, "job_type")),
                "date_posted": str(_row_value(row, "date_posted")),
                "is_remote": bool(_row_value(row, "is_remote", False)),
                "salary_min": str(_row_value(row, "min_amount")),
                "salary_max": str(_row_value(row, "max_amount")),
            })

    raw_count = len(all_jobs)
    seen = set()
    unique_jobs = []
    for job in all_jobs:
        url = job.get("url", "")
        if url and url in seen:
            continue
        if url:
            seen.add(url)
        unique_jobs.append(job)

    for job in unique_jobs:
        job["resume_match_percent"] = compute_resume_match(job)
        job["has_description"] = len(job.get("description", "")) > 80

    filtered = [job for job in unique_jobs if _is_best_fit(job, min_score)]
    filtered.sort(key=lambda job: job["resume_match_percent"], reverse=True)
    _write_jobs_excel(filtered)
    cycle_id = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")

    return jsonify({
        "jobs": filtered,
        "count": len(filtered),
        "raw_count": raw_count,
        "dedup_count": len(unique_jobs),
        "filtered_count": len(filtered),
        "sources_status": {"linkedin": f"ok ({raw_count} found)"},
        "filter_applied": True,
        "min_match_percent": min_score,
        "hours_old": hours_old,
        "excel_url": "/jobs.xlsx",
        "sync": _sync_to_frontend(filtered, cycle_id),
    })


@app.route("/jobs.xlsx", methods=["GET"])
def download_jobs_excel():
    if not os.path.isfile(_EXCEL_PATH):
        return jsonify({"error": "Run a job search before downloading the Excel file."}), 404
    return send_file(
        _EXCEL_PATH,
        as_attachment=True,
        download_name="linkedin_qa_job_openings.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/sources", methods=["GET"])
def list_sources():
    return jsonify({"all": ["linkedin"], "default": ["linkedin"]})


@app.route("/profile", methods=["GET"])
def get_profile():
    return jsonify({
        "profile": USER_PROFILE,
        "skills_count": len(_SKILLS),
        "keywords_count": len(_KEYWORDS),
        "domain_keywords_count": len(_DOMAIN_KEYWORDS),
        "titles_count": len(_TITLES),
        "resume_loaded": bool(_RESUME_TEXT),
        "resume_length_chars": len(_RESUME_TEXT),
        "credentials_configured": {
            name: bool(values.get("username"))
            for name, values in _CREDS.items()
            if isinstance(values, dict)
        },
    })


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "running", "timestamp": datetime.now(timezone.utc).isoformat()})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
