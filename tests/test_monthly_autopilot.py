"""Monthly autopilot tests: fake sheets, fake mailers, recorded local fixtures."""

from __future__ import annotations

import contextlib
import csv
import io
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from api import monthly_autopilot as autopilot  # noqa: E402


ROWS = [
    {
        "client": "Shapla Guest House",
        "domain": "https://example.com",
        "contact emails": "a@example.com;b@example.com",
        "active": "yes",
        "month status": "ready",
    },
    {
        "client": "River View Inn",
        "domain": "https://example.org",
        "contact emails": "c@example.org",
        "active": "1",
        "month status": "2026-12",
    },
    {
        "client": "Paused Property",
        "domain": "https://example.net",
        "contact emails": "d@example.net",
        "active": "no",
        "month status": "ready",
    },
    {
        "client": "Next Month Property",
        "domain": "https://example.co",
        "contact emails": "e@example.co",
        "active": "yes",
        "month status": "2027-01",
    },
]


class FakeSheet:
    def __init__(self, rows):
        self._rows = rows

    def rows(self):
        return self._rows


class RecordingMailer:
    def __init__(self, fail_times=0):
        self.fail_times = fail_times
        self.calls = []

    def send(self, recipients, subject, body, attachments):
        self.calls.append((recipients, subject, body, attachments))
        if len(self.calls) <= self.fail_times:
            raise RuntimeError("simulated mail outage")


class MonthlyAutopilotTests(unittest.TestCase):
    def test_parse_and_select_only_active_ready_clients(self):
        clients = autopilot.parse_clients(ROWS)
        self.assertEqual(len(clients), 4)
        self.assertEqual(clients[0].recipients, ("a@example.com", "b@example.com"))
        selected = autopilot.select_clients(clients, "2026-12")
        self.assertEqual([client.name for client in selected], ["River View Inn", "Shapla Guest House"])
        self.assertTrue(all(client.active for client in selected))

    def test_csv_sheet_client_reads_header(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "clients.csv"
            with path.open("w", newline="", encoding="utf-8") as handle:
                writer = csv.DictWriter(handle, fieldnames=list(ROWS[0]))
                writer.writeheader()
                writer.writerows(ROWS)
            sheet = autopilot.CsvSheetClient(path)
            self.assertEqual(sheet.rows()[0]["client"], "Shapla Guest House")

    def test_dry_run_falls_back_to_checked_in_fixture_when_unconfigured(self):
        empty_env = {
            "SEO_REPORT_SHEET_CSV": "",
            "SEO_REPORT_SHEET_ID": "",
            "GOOGLE_SERVICE_ACCOUNT_JSON": "",
        }
        with patch.dict(os.environ, empty_env):
            sheet = autopilot.build_sheet_from_env(allow_fixture_fallback=True)
        self.assertIsInstance(sheet, autopilot.CsvSheetClient)
        self.assertEqual(sheet.path.name, "sample-clients.csv")
        clients = autopilot.parse_clients(sheet.rows())
        self.assertGreaterEqual(len(clients), 1)
        selected = autopilot.select_clients(clients, "2026-12")
        self.assertGreaterEqual(len(selected), 1)
        self.assertTrue(all(client.active for client in selected))

    def test_send_mode_never_falls_back_to_fixture_when_unconfigured(self):
        empty_env = {
            "SEO_REPORT_SHEET_CSV": "",
            "SEO_REPORT_SHEET_ID": "",
            "GOOGLE_SERVICE_ACCOUNT_JSON": "",
        }
        with patch.dict(os.environ, empty_env):
            with self.assertRaises(ValueError):
                autopilot.build_sheet_from_env()
            with self.assertRaises(ValueError):
                autopilot.build_sheet_from_env(allow_fixture_fallback=False)

    def test_dry_run_prints_exact_payload_and_never_sends(self):
        mailer = RecordingMailer()
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            log = autopilot.SendLog(root / "send-log.jsonl")
            output = io.StringIO()
            with contextlib.redirect_stdout(output):
                outcomes = autopilot.run(
                    FakeSheet(ROWS),
                    month="2026-12",
                    mailer=mailer,
                    log=log,
                    assets_dir=root / "assets",
                    out_dir=root / "out",
                    send=False,
                )
            text = output.getvalue()
            self.assertEqual(len(outcomes), 2)
            self.assertEqual([item["status"] for item in outcomes], ["dry_run", "dry_run"])
            self.assertEqual(mailer.calls, [])
            self.assertIn("To: a@example.com, b@example.com", text)
            self.assertIn("Monthly SEO Visibility Analysis - Shapla Guest House - 2026-12", text)
            self.assertIn("not measured (dry run generated no files)", text)
            self.assertFalse(log.path.exists())

    def test_send_records_log_skips_duplicates_and_retries(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            deck = root / "deck.pptx"
            companion = root / "companion.pdf"
            deck.write_bytes(b"synthetic deck")
            companion.write_bytes(b"synthetic companion")
            mailer = RecordingMailer(fail_times=1)
            log = autopilot.SendLog(root / "send-log.jsonl")
            with patch.object(autopilot, "generate_report", return_value=(deck, companion)):
                with contextlib.redirect_stdout(io.StringIO()) as output:
                    first = autopilot.run(
                        FakeSheet(ROWS),
                        month="2026-12",
                        mailer=mailer,
                        log=log,
                        assets_dir=root / "assets",
                        out_dir=root / "out",
                        send=True,
                    )
                    second = autopilot.run(
                        FakeSheet(ROWS),
                        month="2026-12",
                        mailer=mailer,
                        log=log,
                        assets_dir=root / "assets",
                        out_dir=root / "out",
                        send=True,
                    )
            self.assertEqual([item["status"] for item in first], ["sent", "sent"])
            self.assertEqual([item["status"] for item in second], ["skipped", "skipped"])
            self.assertEqual(first[0]["attempts"], 2)
            self.assertEqual(len(mailer.calls), 3)  # one retry + two sends, then duplicates
            self.assertIn("[sent]", output.getvalue())
            entries = log.entries()
            self.assertEqual(len(entries), 2)
            self.assertEqual(entries[0]["pptx_sha256"], autopilot.sha256(deck))
            self.assertEqual(entries[0]["pdf_sha256"], autopilot.sha256(companion))

    def test_failed_send_is_logged_without_inventing_success(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            deck = root / "deck.pptx"
            companion = root / "companion.pdf"
            deck.write_bytes(b"synthetic deck")
            companion.write_bytes(b"synthetic companion")
            log = autopilot.SendLog(root / "send-log.jsonl")
            with patch.object(autopilot, "generate_report", return_value=(deck, companion)):
                with contextlib.redirect_stdout(io.StringIO()):
                    outcomes = autopilot.run(
                        FakeSheet(ROWS[:2]),
                        month="2026-12",
                        mailer=RecordingMailer(fail_times=99),
                        log=log,
                        assets_dir=root / "assets",
                        out_dir=root / "out",
                        send=True,
                    )
            self.assertTrue(all(item["status"] == "failed" for item in outcomes))
            self.assertTrue(all("simulated mail outage" in item["reason"] for item in outcomes))
            self.assertEqual(log.entries()[0]["attempts"], 2)

    def test_missing_recipients_skip_without_generation(self):
        rows = [{**ROWS[0], "contact emails": ""}]
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            with patch.object(autopilot, "generate_report", side_effect=AssertionError("called")):
                with contextlib.redirect_stdout(io.StringIO()):
                    outcomes = autopilot.run(
                        FakeSheet(rows),
                        month="2026-12",
                        mailer=RecordingMailer(),
                        log=autopilot.SendLog(root / "log.jsonl"),
                        assets_dir=root / "assets",
                        out_dir=root / "out",
                        send=True,
                    )
            self.assertEqual(outcomes[0]["status"], "skipped")
            self.assertEqual(outcomes[0]["reason"], "no contact emails")

    def test_text_pdf_is_a_valid_pdf_without_live_dependencies(self):
        with tempfile.TemporaryDirectory() as temp:
            path = autopilot.write_text_pdf(["Measured title", "One heading"], Path(temp) / "companion.pdf")
            raw = path.read_bytes()
            self.assertTrue(raw.startswith(b"%PDF-1.4"))
            self.assertIn(b"Measured title", raw)
            self.assertTrue(raw.rstrip().endswith(b"%%EOF"))

    def test_generate_report_uses_existing_pipeline_with_synthetic_assets(self):
        from openpyxl import Workbook
        from pptx import Presentation
        from pptx.util import Inches

        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            presentation = Presentation()
            for index in range(4):
                slide = presentation.slides.add_slide(presentation.slide_layouts[6])
                slide.shapes.add_textbox(0, 0, 100, 50).text_frame.text = f"Slide {index + 1}"
            presentation.slides[1].shapes.add_table(2, 4, Inches(1), Inches(1), Inches(6), Inches(2))
            presentation.slides[2].shapes.add_table(2, 3, Inches(1), Inches(1), Inches(6), Inches(2))
            presentation.save(root / "demo-hotel.pptx")

            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Keyword", "Position", "Search Volume", "URL"])
            keywords = [
                "hotel in gulshan", "best hotel dhaka", "luxury resort dhaka", "hotel banani",
                "spa hotel dhaka", "family hotel gulshan", "hotel near airport dhaka",
                "boutique hotel dhaka", "hotel with pool dhaka", "budget hotel banani",
                "hotel restaurant dhaka", "hotel booking dhaka",
            ]
            for index, keyword in enumerate(keywords):
                sheet.append([keyword, index + 1, 200 - index * 5, "https://example.com"])
            workbook.save(root / "demo-hotel.xlsx")

            client = autopilot.Client("Demo Hotel", "https://example.com", ("a@example.com",), True, "ready")
            deck, companion = autopilot.generate_report(client, root, root / "out", "2026-12")
            self.assertTrue(deck.is_file())
            self.assertTrue(companion.is_file())
            self.assertTrue(deck.read_bytes().startswith(b"PK\x03\x04"))
            self.assertTrue(companion.read_bytes().startswith(b"%PDF-1.4"))


if __name__ == "__main__":
    unittest.main()
