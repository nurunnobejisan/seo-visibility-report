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

Or run the standalone CLI pipeline directly:

```bash
python -m api.seo_visibility_report \
  --template template.pptx \
  --xlsx keywords.xlsx \
  --pdf semrush-audit.pdf \
  --target-url https://example.com/ \
  --output report.pptx
```

### CLI Flags (`api.seo_visibility_report`)

| Flag | Required | Description |
| --- | --- | --- |
| `--template` | Yes | PowerPoint template (`.pptx`) |
| `--xlsx` | Yes | Keyword list workbook (`.xlsx`) |
| `--pdf` | No | Optional Semrush audit report (`.pdf`); falls back to Excel if omitted |
| `--output` | No | Output `.pptx` path (defaults to `Monthly SEO Visibility Analysis - <Property>.pptx`) |
| `--full-list-url` | No | Optional URL for the Full Keyword List link on Slide 4 |
| `--target-url` | No | Optional website URL to crawl and match services against the workbook |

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

Run lint and tests:

```bash
ruff check api tests
python -m unittest discover -s tests -v
```

## Sample Input & Output Schemas

### Input Workbook (`.xlsx`)
Recognized columns include `Keyword` / `Query`, `Position` / `Rank`, `Search Volume` / `Volume`, `URL` / `Landing Page`, and optional previous/baseline rank columns.

### `POST /crawl` Request & Response

```json
// Request
{
  "target_url": "https://example.com/",
  "property_title": "Example Property"
}

// Response (200 OK)
{
  "target_url": "https://example.com/",
  "page_title": "Example Property",
  "crawled_pages": 4,
  "crawled_urls": ["https://example.com/", "https://example.com/services"],
  "sitemap_urls": 12,
  "page_topics": ["Services", "About"],
  "website_services": ["Lodging", "Spa"],
  "workbook_services": ["Lodging"],
  "matched_services": ["Lodging"],
  "unmatched_services": [],
  "workbook_keyword_count": 48
}
```

### `X-Report-Summary` Header (base64-encoded JSON)

```json
{
  "property_name": "Example Property",
  "slide_count": 6,
  "is_brand_hosted": false,
  "pdf_included": true,
  "tracked_count": 10,
  "ancillary_count": 15,
  "top10_count": 8,
  "rank_buckets": { "top3": 2, "pos4_10": 6, "pos11_20": 4, "pos21_40": 3 },
  "tracked_preview": [],
  "ancillary_preview": []
}
```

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

```mermaid
flowchart LR
    UI["index.html / CLI"] --> API["api/index.py (Flask Validation, SSRF Guard, SHA-256 Cache)"]
    API --> PIPE["api/seo_visibility_report.py"]
    PIPE --> XLSX["Workbook & PDF Extraction"]
    PIPE --> CRAWL["Bounded Website & Sitemap Crawler"]
    XLSX --> DECK["python-pptx Deck Builder"]
    CRAWL --> DECK
    DECK --> OUT[".pptx Binary + X-Report-Summary JSON"]
```

The Flask layer owns validation, caching, concurrency and HTTP concerns. The report module owns all deck-building logic and has no Flask dependency, so it can be reused from scripts.

## Project Structure

```text
seo-visibility-report/
├── api/
│   ├── index.py                   # Flask HTTP endpoints (/health, /crawl, /generate), SSRF & upload guards
│   └── seo_visibility_report.py   # Standalone crawl, workbook/PDF parsing & PPTX pipeline + CLI
├── tests/
│   ├── test_app.py                # End-to-end Flask & deck generation tests
│   ├── test_crawl_security.py     # SSRF policy, decompression limits & host normalization tests
│   └── test_validation.py         # Upload validation & cache-key tests
├── index.html                     # Single-page browser interface
├── pyproject.toml                 # Package metadata, Ruff & Pytest configuration
├── requirements.txt               # Runtime dependencies
├── vercel.json                    # Vercel Python runtime routing
└── .env.example                   # Optional PORT / LOG_LEVEL configuration
```

## Ecosystem

Part of the [`nurunnobejisan`](https://github.com/nurunnobejisan/nurunnobejisan) Search + AI ecosystem:

- [`SEO-Studio`](https://github.com/nurunnobejisan/SEO-Studio) — Universal SEO & GEO auditing web app and Chrome MV3 extension
- [`seo-studio-wp`](https://github.com/nurunnobejisan/seo-studio-wp) — Companion WordPress plugin (`llms.txt`, JSON-LD, AI crawler policy, Bangla slugs)
- [`banglish-normalizer`](https://github.com/nurunnobejisan/banglish-normalizer) — Detection, transliteration, and normalization for Banglish & Bangla text

## Deploying to Vercel

`vercel.json` rewrites all routes to `api/index.py`. Import the project in Vercel, add the Python runtime, and deploy; no environment variables are required.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). Pull requests should include a test for every behaviour change and never contain real client files.

## License

MIT — see [LICENSE](LICENSE).
