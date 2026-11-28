"""Edge-case tests for the upload and URL validation helpers."""

from __future__ import annotations

import io
import sys
import tempfile
import unittest
from pathlib import Path

from werkzeug.datastructures import FileStorage

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from api.index import (  # noqa: E402
    ValidationError,
    _cache_key,
    _download_filename,
    _extract_report_summary_header,
    _save_validated_upload,
    _validate_target_url,
)


def _upload(payload: bytes, filename: str) -> FileStorage:
    return FileStorage(stream=io.BytesIO(payload), filename=filename)


class TargetUrlValidationTests(unittest.TestCase):
    def test_blank_url_is_allowed_and_returned_blank(self) -> None:
        self.assertEqual(_validate_target_url(""), "")
        self.assertEqual(_validate_target_url("   "), "")

    def test_scheme_less_domain_gets_https(self) -> None:
        self.assertEqual(_validate_target_url("example.com"), "https://example.com")
        self.assertEqual(_validate_target_url("  example.com/path  "), "https://example.com/path")

    def test_http_and_https_are_preserved(self) -> None:
        self.assertEqual(_validate_target_url("http://example.com"), "http://example.com")
        self.assertEqual(_validate_target_url("HTTPS://EXAMPLE.COM/"), "HTTPS://EXAMPLE.COM/")

    def test_unsupported_schemes_are_rejected(self) -> None:
        with self.assertRaises(ValidationError):
            _validate_target_url("ftp://example.com")
        with self.assertRaises(ValidationError):
            _validate_target_url("file:///etc/passwd")

    def test_local_and_single_label_hosts_are_rejected(self) -> None:
        for host in ("localhost", "127.0.0.1", "0.0.0.0", "::1", "intranet", "printer.local"):
            with self.subTest(host=host), self.assertRaises(ValidationError):
                _validate_target_url("http://" + host)

    def test_private_reserved_and_link_local_ips_are_rejected(self) -> None:
        for host in ("10.0.0.5", "192.168.1.1", "172.16.0.1", "169.254.169.254", "fd00::1"):
            with self.subTest(host=host), self.assertRaises(ValidationError):
                _validate_target_url("http://" + host)

    def test_public_ip_and_domain_are_accepted(self) -> None:
        self.assertEqual(_validate_target_url("https://8.8.8.8/"), "https://8.8.8.8/")
        self.assertEqual(_validate_target_url("https://thenines.com/"), "https://thenines.com/")

    def test_shorthand_and_trailing_dot_bypasses_are_rejected(self) -> None:
        for url in ("http://127.1/admin", "http://localhost./admin", "http://2130706433/"):
            with self.subTest(url=url), self.assertRaises(ValidationError):
                _validate_target_url(url)


class DownloadFilenameTests(unittest.TestCase):
    def test_path_separators_are_sanitised(self) -> None:
        name = _download_filename("../../etc/passwd")
        self.assertTrue(name.startswith("seo_visibility_report_"))
        self.assertTrue(name.endswith(".pptx"))
        self.assertNotIn("/", name)
        self.assertNotIn("\\", name)

    def test_blank_property_gets_fallback(self) -> None:
        self.assertEqual(
            _download_filename("   "), "seo_visibility_report_Property_Name.pptx"
        )

    def test_windows_reserved_characters_are_replaced(self) -> None:
        name = _download_filename('Hotel: "Shoals"?')
        self.assertNotIn('"', name)
        self.assertNotIn(":", name)
        self.assertNotIn("?", name)


class UploadValidationTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.temp_dir = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_missing_filename(self) -> None:
        with self.assertRaisesRegex(ValidationError, "required"):
            _save_validated_upload(_upload(b"PK\x03\x04data", ""), self.temp_dir, ".xlsx", (b"PK\x03\x04",), "Workbook")

    def test_wrong_extension(self) -> None:
        with self.assertRaisesRegex(ValidationError, r"\.xlsx"):
            _save_validated_upload(_upload(b"PK\x03\x04data", "notes.txt"), self.temp_dir, ".xlsx", (b"PK\x03\x04",), "Workbook")

    def test_empty_file(self) -> None:
        with self.assertRaisesRegex(ValidationError, "empty"):
            _save_validated_upload(_upload(b"", "empty.xlsx"), self.temp_dir, ".xlsx", (b"PK\x03\x04",), "Workbook")

    def test_bad_magic_bytes(self) -> None:
        with self.assertRaisesRegex(ValidationError, "signature"):
            _save_validated_upload(_upload(b"NOT_A_ZIP", "bad.xlsx"), self.temp_dir, ".xlsx", (b"PK\x03\x04",), "Workbook")

    def test_oversized_file(self) -> None:
        with self.assertRaisesRegex(ValidationError, "exceeds"):
            _save_validated_upload(
                _upload(b"PK\x03\x04TOO_BIG", "big.xlsx"),
                self.temp_dir,
                ".xlsx",
                (b"PK\x03\x04",),
                "Workbook",
                max_bytes=5,
            )

    def test_valid_file_is_written(self) -> None:
        saved = _save_validated_upload(
            _upload(b"PK\x03\x04valid", "good.xlsx"), self.temp_dir, ".xlsx", (b"PK\x03\x04",), "Workbook"
        )
        self.assertEqual(saved.read_bytes(), b"PK\x03\x04valid")


class CacheKeyAndSummaryTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.temp_dir = Path(self._tmp.name)
        self.template = self.temp_dir / "template.pptx"
        self.workbook = self.temp_dir / "keywords.xlsx"
        self.template.write_bytes(b"PK\x03\x04template")
        self.workbook.write_bytes(b"PK\x03\x04workbook")

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_key_is_deterministic(self) -> None:
        first = _cache_key(self.template, self.workbook)
        self.assertEqual(first, _cache_key(self.template, self.workbook))

    def test_key_changes_with_url_pdf_and_content(self) -> None:
        baseline = _cache_key(self.template, self.workbook)
        self.assertNotEqual(baseline, _cache_key(self.template, self.workbook, target_url="https://a.com"))
        pdf = self.temp_dir / "audit.pdf"
        pdf.write_bytes(b"%PDF-1.7 one")
        self.assertNotEqual(baseline, _cache_key(self.template, self.workbook, pdf))
        pdf.write_bytes(b"%PDF-1.7 two")
        self.assertNotEqual(
            _cache_key(self.template, self.workbook, pdf), _cache_key(self.template, self.workbook, self.temp_dir / "other.pdf")
        )
        self.workbook.write_bytes(b"PK\x03\x04changed")
        self.assertNotEqual(baseline, _cache_key(self.template, self.workbook))

    def test_summary_header_is_empty_for_corrupt_pptx(self) -> None:
        self.assertEqual(_extract_report_summary_header(b"not a pptx", "Property", False), "")


if __name__ == "__main__":
    unittest.main()
