# LinkedIn QA Job Matcher

> Find LinkedIn QA and test automation job postings that match your resume and saved profile keywords.

## About

This local Flask service searches LinkedIn with JobSpy, scores listings against the resume and matching terms in `user_profile.json`, and returns only relevant QA and testing jobs.

## Features

- LinkedIn-only job search.
- Resume-aware matching: skills are used for scoring only when they appear in the configured resume.
- Testing-domain matching is required, so general software jobs do not pass based on shared tools alone.
- Configurable keywords, preferred titles, excluded terms, and minimum match score in `user_profile.json`.
- Posting-age filter with past 24 hours, 3 days, or 7 days in the dashboard; defaults to the past week.
- Filtering is always enabled; callers cannot disable it or lower the configured minimum score.
- Duplicate LinkedIn posting URLs are returned once.
- Creates an Excel workbook of matching job openings with clickable LinkedIn URLs after every search.
- Optional Docker deployment.

## Setup

### Prerequisites

- Python 3.11+
- Docker Desktop (optional)

### Install and run

```bash
pip install -r requirements.txt
python scraper.py
# Runs on http://localhost:5000
```

To run with Docker:

```bash
docker compose up --build
```

## API

### `POST /scrape`

Search LinkedIn and return only jobs meeting the configured profile-match threshold. The service always searches LinkedIn; any `sources` or `filter_by_profile` request fields are ignored.
`hours_old` sets the posting-age window in hours and defaults to `168` (the past week). The dashboard offers 24-, 72-, and 168-hour filters.

```json
{
  "keywords": "QA Engineer OR Test Automation Engineer OR SDET",
  "location": "Noida, India",
  "num_jobs": 20,
  "hours_old": 168,
  "min_match_percent": 35
}
```

`min_match_percent` may increase the configured profile threshold but cannot lower it or disable filtering.

Every result has `source: "linkedin"` and a `resume_match_percent`. The response includes counts and source status.
Each search also writes `job_openings.xlsx` in the project directory. Download it from the dashboard or `GET /jobs.xlsx`. The workbook contains the filtered job results, their URLs, posting details, match scores, and descriptions.

### Matching configuration

Edit `user_profile.json` to set `skills`, `keywords`, `domain_keywords`, `preferred_titles`, `exclude_keywords`, and `min_match_percent`. Skills are used as resume terms only when they appear in the configured resume. A result must match the testing domain, at least two profile terms, and either a preferred title or saved keyword, in addition to meeting the score threshold.

## License

MIT


## Note:

Add a credential.json file in root and paste below in json and update the required details:

{
  "linkedin": {
    "username": "your-email",
    "password": "your-password"
  }
}