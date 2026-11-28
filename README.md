# SEO Visibility Report

<div align="center">

[![CI](https://img.shields.io/github/actions/workflow/status/nurunnobejisan/seo-visibility-report/ci.yml?branch=main&style=flat-square&logo=githubactions&logoColor=white)](https://github.com/nurunnobejisan/seo-visibility-report/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776ab?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/license-MIT-22c55e?style=flat-square&logo=opensourceinitiative&logoColor=white)](LICENSE)
[![Stars](https://img.shields.io/github/stars/nurunnobejisan/seo-visibility-report?style=flat-square&logo=github)](https://github.com/nurunnobejisan/seo-visibility-report/stargazers)
[![PRs welcome](https://img.shields.io/badge/PRs-welcome-7c3aed?style=flat-square)](CONTRIBUTING.md)

</div>

A Python pipeline that turns crawl data and keyword workbooks into a client-ready SEO visibility deck (PPTX) plus a compact JSON summary for the browser. Ships as a Flask app and deploys to Vercel.

**[Live demo](https://seo-vercel-rho.vercel.app)** · **[Contributing](CONTRIBUTING.md)** · **[Report an issue](https://github.com/nurunnobejisan/seo-visibility-report/issues/new/choose)**

## Features

- Crawls a target website (homepage, linked subpages, sitemap discovery) to extract titles, headings and service signals.
- Reads keyword workbooks (`.xlsx`) and optional Semrush PDF briefs to extract property name, brand and locations.
- Generates a branded PPTX from a template, with rank buckets, tracked keywords and ancillary keywords.
- Returns a base64-encoded `X-Report-Summary` header so the UI can preview results without downloading the deck.
- Validates uploads (extension, magic bytes, size) and blocks SSRF targets including private, loopback, link-local and reserved IPs.
- Caches generated decks by content hash; a bounded semaphore prevents concurrent build storms.
- Monthly autopilot: reads active clients from a Google Sheet, generates each ready client's deck + text-companion PDF, and emails them. Dry run by default; real sending requires `--send`.

## Tech stack

Python · Flask · Flask-CORS · python-pptx · pypdf · PyMuPDF · openpyxl · pandas · Pillow

## Installation

```bash
git clone https://github.com/nurunnobejisan/seo-visibility-report.git
cd seo-visibility-report
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

## Usage

Start the API locally:

```bash
python -m api.index                 # http://localhost:8080
```

Generate a report from the browser (`index.html`) or with `curl`:

```bash
curl -X POST http://localhost:8080/generate \
  -F "template=@template.pptx" \
  -F "xlsx=@keywords.xlsx" \
  -F "target_url=https://example.com/" \
  -o report.pptx
```

Preview a site without generating a deck:

```bash
curl -X POST http://localhost:8080/crawl \
  -H 'Content-Type: application/json' \
  -d '{"target_url": "https://example.com/"}'
```

Run the tests:

```bash
python -m unittest discover -s tests -v
```

### Monthly report autopilot

Install the optional Sheets client only when sending from Google Sheets:

```bash
pip install google-api-python-client google-auth
```

Copy `.env.example` to `.env` (gitignored) and fill it from secrets. The sheet needs the columns `client`, `domain`, `contact emails`, `active`, `month status`; a status of `ready` or the target `YYYY-MM` marks a client ready. Per-client assets stay outside the repo in `SEO_REPORT_ASSETS_DIR` as `<client-slug>.pptx`, `<client-slug>.xlsx` and optional `<client-slug>.pdf`.

```bash
# 1. Dry run — the default. Prints exact recipients, subject and attachments.
python -m api.monthly_autopilot --month 2026-12

# 2. Real generation + sending only with explicit opt-in.
python -m api.monthly_autopilot --month 2026-12 --send
```

Every run is a dry run unless `--send` is given. A dry run generates no files, makes no network calls and sends no email; attachment hashes show `not measured`. A real run logs client, month, recipients, file hashes, attempt count and outcome to a gitignored JSONL file, skips identical decks already sent, and retries a failed send twice. Failures stay labelled `failed` — never silently counted as sent.

The scheduled `.github/workflows/monthly-report.yml` runs monthly in dry-run mode; only a manual `workflow_dispatch` with `send: true` may send. **The workflow makes no commits** (bot commits: zero); the send log is an upload artifact.

## API

| Endpoint | Method | Purpose |
| --- | --- | --- |
| `/health` | GET | Service status, PyMuPDF availability, upload limits |
| `/crawl` | POST | Crawl a target URL and compare website vs workbook services |
| `/generate` | POST | Validate uploads, build and return the PPTX report |
| `/` | GET | Single-page browser UI |

Every response carries an `X-Request-Id` header for correlation with structured JSON logs.

### Upload limits

- 12 MB total request body (`MAX_CONTENT_LENGTH`)
- 5 MB per uploaded file (`MAX_FILE_BYTES`)
- Accepted: `.pptx` and `.xlsx` with a ZIP signature (`PK\x03\x04`), `.pdf` with `%PDF-`

### Target URL policy

Target URLs are checked against a single shared SSRF policy: only `http`/`https`
URLs with public hosts are accepted, including URLs extracted from uploaded
PDFs/workbooks and every redirect followed by the crawler. Hostnames that
resolve to shorthand, trailing-dot, loopback, link-local or IPv4-mapped
addresses are rejected. Fetched pages are capped at 750 KB after decoding as
well as on the wire, so compressed responses cannot exhaust worker memory.

## Architecture

```text
index.html ──POST /generate──> api/index.py
                                  │  validate URL + uploads
                                  │  SHA-256 cache key (template, xlsx, pdf, URL, script)
                                  ▼
                       api/seo_visibility_report.py
                       ├── workbook profile + keyword extraction
                       ├── crawl (homepage, subpages, sitemap)
                       ├── template manipulation (python-pptx)
                       └── output: .pptx + X-Report-Summary JSON
```

The Flask layer owns validation, caching, concurrency and HTTP concerns. The report module owns all deck-building logic and has no Flask dependency, so it can be reused from scripts.

## Deploying to Vercel

`vercel.json` rewrites all routes to `api/index.py`. Import the project in Vercel, add the Python runtime, and deploy; no environment variables are required.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). Pull requests should include a test for every behaviour change and never contain real client files.

## License

MIT — see [LICENSE](LICENSE).
