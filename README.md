# SEO Visibility Report

A Python pipeline that turns crawl data and keyword workbooks into a client-ready SEO visibility deck (PPTX, PDF) plus a web report, deployed as a Flask app on Vercel.

## Live demo

[seo-vercel-rho.vercel.app](https://seo-vercel-rho.vercel.app)

## Features

- Crawls a target website (homepage, subpages, sitemap discovery) to extract headings, titles, and service signals
- Reads keyword workbooks (XLSX) and PDF briefs to extract property name, brand, and locations
- Generates a branded SEO visibility presentation (PPTX) and PDF from templates
- Flask API with upload, crawl, and generate endpoints, served behind Vercel rewrites
- Unit tests for the report builder and API routes

## Tech stack

Python · Flask · python-pptx · pypdf · PyMuPDF · openpyxl · pandas · Pillow

## How to run

```bash
pip install -r requirements.txt
python -m api.index            # or: vercel dev
python -m unittest discover tests
```

## License

MIT
