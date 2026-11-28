# Contributing to SEO Visibility Report

Thanks for improving the report generator. This project is small, so keep changes focused and testable.

## Development setup

```bash
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python -m api.index                 # local Flask server on port 8080
python -m unittest discover -s tests -v
```

Python 3.10+ is supported. The CI matrix runs 3.10, 3.11 and 3.12.

## Ground rules

- **Never commit client data.** Templates, workbooks and PDFs used in tests must be synthetic or loaded from paths supplied via environment variables. Do not add real hotel/customer files.
- **No network calls in unit tests.** SSRF and crawl logic must be tested with local validation or mocks.
- **One concern per pull request.** Add or update tests for every behaviour change.
- Use conventional commit messages (`feat:`, `fix:`, `docs:`, `test:`, `ci:`, `refactor:`).

## Optional local end-to-end fixtures

The two end-to-end tests are skipped unless these files exist locally:

| Variable | File |
| --- | --- |
| `SEO_REPORT_TEMPLATE` | A branded `.pptx` template |
| `SEO_REPORT_BRAND_XLSX` | Keyword workbook (`.xlsx`) |
| `SEO_REPORT_BRAND_PDF` | Semrush audit PDF (`.pdf`) |
| `SEO_REPORT_STANDALONE_XLSX` | Raw organic-positions export (`.xlsx`) |

Keep these files outside the repository and point the variables at them.

## Pull requests

1. Fork and create a branch from `main` (for example `test/add-validation-edge-cases`).
2. Run `python -m unittest discover -s tests -v` locally.
3. Open a PR using the template and describe the observable change.
4. CI must pass before merge; squash or merge commits are both fine.

## Reporting bugs

Include the Python version, endpoint called, request shape (never real files), the observed response and the expected response.
