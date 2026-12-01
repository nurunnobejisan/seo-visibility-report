"""Regression tests for the shared SSRF policy used by the crawler."""

from __future__ import annotations

import gzip
import io
import sys
import unittest
import urllib.error
import urllib.request
import zlib
from pathlib import Path
from unittest.mock import patch

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from api import seo_visibility_report as report  # noqa: E402


class PublicUrlPolicyTests(unittest.TestCase):
    def test_public_urls_are_accepted(self) -> None:
        for url in (
            "https://thenines.com/",
            "http://8.8.8.8/path",
            "https://example.com.:443/a",
        ):
            with self.subTest(url=url):
                self.assertTrue(report.is_public_http_url(url))

    def test_internal_and_reserved_urls_are_rejected(self) -> None:
        for url in (
            "http://127.1/admin",
            "http://localhost./admin",
            "http://169.254.169.254/latest/meta-data/",
            "http://[::ffff:127.0.0.1]/",
            "https://intranet.local/",
            "file:///etc/passwd",
        ):
            with self.subTest(url=url):
                self.assertFalse(report.is_public_http_url(url))

    def test_fetch_refuses_internal_url_before_network_access(self) -> None:
        with self.assertRaises(ValueError):
            report._fetch_html("http://169.254.169.254/latest/meta-data/")

    def test_redirect_to_internal_host_is_blocked(self) -> None:
        handler = report._PublicOnlyRedirectHandler()
        request = urllib.request.Request("https://example.com/")
        with self.assertRaises(urllib.error.HTTPError):
            handler.redirect_request(request, None, 302, "Found", {}, "http://127.1/admin")


class _EncodedResponse(io.BytesIO):
    def __init__(self, payload: bytes, encoding: str) -> None:
        super().__init__(payload)
        self.headers = {"Content-Encoding": encoding}

    def geturl(self) -> str:
        return "https://example.com/"


class CompressionLimitTests(unittest.TestCase):
    def test_gzip_bomb_is_bounded(self) -> None:
        payload = gzip.compress(b"0" * (20 * 1024 * 1024))
        with patch.object(
            report._PUBLIC_URL_OPENER, "open", return_value=_EncodedResponse(payload, "gzip")
        ):
            text, final_url = report._fetch_html("https://example.com/", timeout=1)
        self.assertLessEqual(len(text), report.MAX_HTML_BYTES)
        self.assertEqual(final_url, "https://example.com/")

    def test_deflate_bomb_is_bounded(self) -> None:
        payload = zlib.compress(b"0" * (20 * 1024 * 1024))
        with patch.object(
            report._PUBLIC_URL_OPENER, "open", return_value=_EncodedResponse(payload, "deflate")
        ):
            text, _ = report._fetch_html("https://example.com/", timeout=1)
        self.assertLessEqual(len(text), report.MAX_HTML_BYTES)

    def test_small_gzip_response_still_decodes(self) -> None:
        payload = gzip.compress(b"<title>Hello</title>")
        with patch.object(
            report._PUBLIC_URL_OPENER, "open", return_value=_EncodedResponse(payload, "gzip")
        ):
            text, _ = report._fetch_html("https://example.com/", timeout=1)
        self.assertEqual(text, "<title>Hello</title>")


class PdfDerivedTargetTests(unittest.TestCase):
    def test_internal_url_from_pdf_is_not_crawled(self) -> None:
        seen: list[str] = []

        class StopCrawl(Exception):
            pass

        def fake_crawl(url: str, **_kwargs) -> dict:
            seen.append(url)
            raise StopCrawl

        audit = {
            "audited_url": "http://169.254.169.254/latest/meta-data/",
            "errors": 0,
            "warnings": 0,
            "notices": 0,
            "crawled_pages": 0,
            "top_issues": [],
            "site_health": "N/A",
        }
        with patch.object(report, "PdfReader", lambda _path: object()), patch.object(
            report, "parse_site_audit", lambda *_args, **_kwargs: audit
        ), patch.object(report, "crawl_target_website", fake_crawl):
            with self.assertRaises(StopCrawl):
                report.build(
                    Path("missing.pptx"),
                    Path("audit.pdf"),
                    Path("keywords.xlsx"),
                    Path("out.pptx"),
                )
        self.assertEqual(seen, [""])


class HostNormalizationTests(unittest.TestCase):
    def test_extract_property_brand_preserves_leading_w_after_www_strip(self) -> None:
        brand_tokens, _ = report.extract_property_brand_and_locations(
            "Waterfront Resort",
            target_url="https://www.waterfront.example.com/",
        )
        self.assertIn("waterfront", brand_tokens)
        self.assertNotIn("aterfront", brand_tokens)


if __name__ == "__main__":
    unittest.main()
