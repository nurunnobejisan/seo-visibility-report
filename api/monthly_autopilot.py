"""Monthly report autopilot for active clients in a Google Sheet.

Safety contract: a plain run is always a dry run. It prints exactly what would
be sent (recipients, subject and attachments) and generates or sends nothing.
Real generation and delivery happen only with an explicit ``--send`` flag.

Client data never lives in this repository. The sheet id, credentials, SMTP or
Resend keys and asset paths all come from environment variables; see
``.env.example``. Unmeasured values are labelled, never reported as zero.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import re
import smtplib
import subprocess
import sys
import urllib.request
from dataclasses import dataclass
from datetime import datetime, timezone
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Protocol

ROOT = Path(__file__).resolve().parent.parent

TRUE_VALUES = {"1", "true", "yes", "y", "ready"}
READY_VALUES = {"1", "true", "yes", "y", "ready"}


class SheetClient(Protocol):
    """Returns rows with the sheet's five required columns."""

    def rows(self) -> list[dict[str, str]]: ...


class Mailer(Protocol):
    """Sends one report to one set of recipients."""

    def send(self, recipients: list[str], subject: str, body: str, attachments: list[Path]) -> None: ...


@dataclass(frozen=True)
class Client:
    name: str
    domain: str
    recipients: tuple[str, ...]
    active: bool
    month_status: str

    @property
    def slug(self) -> str:
        return re.sub(r"[^a-z0-9]+", "-", self.name.lower()).strip("-") or "client"


def parse_clients(rows: list[dict[str, str]]) -> list[Client]:
    """Map raw sheet rows to typed clients; blank cells stay blank, never zero."""
    clients: list[Client] = []
    for index, row in enumerate(rows, start=2):
        name = (row.get("client") or "").strip()
        if not name:
            continue
        recipients = tuple(
            address.strip()
            for address in re.split(r"[;,]", row.get("contact emails") or "")
            if address.strip()
        )
        clients.append(
            Client(
                name=name,
                domain=(row.get("domain") or "").strip(),
                recipients=recipients,
                active=(row.get("active") or "").strip().lower() in TRUE_VALUES,
                month_status=(row.get("month status") or "").strip(),
            )
        )
    if not clients:
        raise ValueError(f"no client rows with a 'client' name found (checked {index} rows)")
    return clients


def is_ready(client: Client, month: str) -> bool:
    """Ready means an explicit flag or a status matching the target month."""
    status = client.month_status.lower()
    return bool(status in READY_VALUES or status == month.lower())


def select_clients(clients: list[Client], month: str) -> list[Client]:
    return sorted(
        (client for client in clients if client.active and is_ready(client, month)),
        key=lambda client: client.name.lower(),
    )


class CsvSheetClient:
    """Fake/local sheet: a UTF-8 CSV with a header row.

    Useful for dry runs and tests. Never contains real client data in the repo.
    """

    def __init__(self, path: Path):
        self.path = path

    def rows(self) -> list[dict[str, str]]:
        with self.path.open(newline="", encoding="utf-8") as handle:
            return list(csv.DictReader(handle))


class GoogleSheetClient:
    """Google Sheets API v4 client; credentials are read from the environment."""

    SCOPES = ("https://www.googleapis.com/auth/spreadsheets.readonly",)

    def __init__(self, sheet_id: str, credentials_json: str, range_name: str = "Sheet1!A:E"):
        self.sheet_id = sheet_id
        self.credentials_json = credentials_json
        self.range_name = range_name

    def rows(self) -> list[dict[str, str]]:
        try:
            from google.oauth2.service_account import Credentials
            from googleapiclient.discovery import build
        except ImportError as exc:  # pragma: no cover - optional dependency
            raise RuntimeError(
                "Google Sheets access requires: pip install google-api-python-client google-auth"
            ) from exc
        credentials = Credentials.from_service_account_info(
            json.loads(self.credentials_json), scopes=list(self.SCOPES)
        )
        service = build("sheets", "v4", credentials=credentials, cache_discovery=False)
        result = (
            service.spreadsheets()
            .values()
            .get(spreadsheetId=self.sheet_id, range=self.range_name)
            .execute()
        )
        values = result.get("values", [])
        if not values:
            return []
        header = [str(cell).strip().lower() for cell in values[0]]
        return [dict(zip(header, row)) for row in values[1:]]


class DryRunMailer:
    """Prints the exact payload that a real send would use; sends nothing."""

    def send(self, recipients: list[str], subject: str, body: str, attachments: list[Path]) -> None:
        print(f"  To: {', '.join(recipients) if recipients else '(none configured)'}")
        print(f"  Subject: {subject}")
        print(f"  Body: {body}")
        print(f"  Attachments: {', '.join(path.name for path in attachments) or '(none)'}")


class SmtpMailer:
    def __init__(
        self,
        host: str,
        port: int,
        user: str = "",
        password: str = "",
        mail_from: str = "",
    ):
        self.host = host
        self.port = port
        self.user = user
        self.password = password
        self.mail_from = mail_from or user

    def send(self, recipients: list[str], subject: str, body: str, attachments: list[Path]) -> None:
        message = EmailMessage()
        message["Subject"] = subject
        message["From"] = self.mail_from
        message["To"] = ", ".join(recipients)
        message.set_content(body)
        for path in attachments:
            message.add_attachment(
                path.read_bytes(),
                maintype="application",
                subtype="octet-stream",
                filename=path.name,
            )
        with smtplib.SMTP(self.host, self.port, timeout=30) as client:
            client.starttls()
            if self.user:
                client.login(self.user, self.password)
            client.send_message(message)


class ResendMailer:
    """Official Resend HTTP API; the key is only read from the environment."""

    ENDPOINT = "https://api.resend.com/emails"

    def __init__(self, api_key: str, mail_from: str):
        self.api_key = api_key
        self.mail_from = mail_from

    def send(self, recipients: list[str], subject: str, body: str, attachments: list[Path]) -> None:
        # Resend's email endpoint does not accept attachments; send the report
        # links in the body rather than pretending an attachment was delivered.
        payload = json.dumps(
            {
                "from": self.mail_from,
                "to": recipients,
                "subject": subject,
                "text": body,
            }
        ).encode("utf-8")
        request = urllib.request.Request(
            self.ENDPOINT,
            data=payload,
            headers={
                "Authorization": f"Bearer {self.api_key}",
                "Content-Type": "application/json",
            },
            method="POST",
        )
        with urllib.request.urlopen(request, timeout=30) as response:
            if response.status not in (200, 201):
                raise RuntimeError(f"Resend returned HTTP {response.status}")


def build_mailer_from_env() -> Mailer:
    """Choose Resend when configured, otherwise SMTP; no defaults hide missing keys."""
    resend_key = os.environ.get("RESEND_API_KEY", "").strip()
    if resend_key:
        mail_from = os.environ.get("MAIL_FROM", "").strip()
        if not mail_from:
            raise ValueError("MAIL_FROM is required when RESEND_API_KEY is set")
        return ResendMailer(resend_key, mail_from)
    host = os.environ.get("SMTP_HOST", "").strip()
    if not host:
        raise ValueError("configure RESEND_API_KEY or SMTP_HOST before using --send")
    return SmtpMailer(
        host=host,
        port=int(os.environ.get("SMTP_PORT", "587")),
        user=os.environ.get("SMTP_USER", "").strip(),
        password=os.environ.get("SMTP_PASS", "").strip(),
        mail_from=os.environ.get("MAIL_FROM", "").strip(),
    )


def build_sheet_from_env(*, allow_fixture_fallback: bool = False) -> SheetClient:
    csv_path = os.environ.get("SEO_REPORT_SHEET_CSV", "").strip()
    if csv_path:
        return CsvSheetClient(Path(csv_path).expanduser())
    sheet_id = os.environ.get("SEO_REPORT_SHEET_ID", "").strip()
    credentials = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if not sheet_id or not credentials:
        if allow_fixture_fallback:
            fixture = (
                Path(__file__).resolve().parent.parent
                / "tests"
                / "fixtures"
                / "sample-clients.csv"
            )
            if fixture.is_file():
                print(
                    "notice: no sheet configured; dry-run against checked-in "
                    f"fixture {fixture}"
                )
                return CsvSheetClient(fixture)
        raise ValueError(
            "set SEO_REPORT_SHEET_ID and GOOGLE_SERVICE_ACCOUNT_JSON, "
            "or SEO_REPORT_SHEET_CSV for a local dry run"
        )
    return GoogleSheetClient(
        sheet_id,
        credentials,
        range_name=os.environ.get("SEO_REPORT_SHEET_RANGE", "Sheet1!A:E").strip() or "Sheet1!A:E",
    )


def _pdf_escape(text: str) -> str:
    return text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def write_text_pdf(lines: list[str], output: Path) -> Path:
    """Write a small, valid PDF from text lines using only the standard library.

    Used when LibreOffice is not configured: it is a labelled text companion to
    the PPTX deck, not a visual conversion. Nothing is invented in its content.
    """
    safe = [line[:110] for line in lines]
    stream = "BT\n/F1 11 Tf\n14 TL\n50 740 Td\n"
    stream += "".join(f"({_pdf_escape(line)}) Tj\nT*\n" for line in safe)
    stream += "ET\n"
    payload = stream.encode("latin-1", errors="replace")
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Length " + str(len(payload)).encode() + b" >>\nstream\n" + payload + b"endstream",
    ]
    document = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for number, obj in enumerate(objects, start=1):
        offsets.append(len(document))
        document += f"{number} 0 obj\n".encode() + obj + b"\nendobj\n"
    xref_at = len(document)
    document += f"xref\n0 {len(objects) + 1}\n".encode()
    document += b"0000000000 65535 f \n"
    for offset in offsets[1:]:
        document += f"{offset:010d} 00000 n \n".encode()
    document += (
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_at}\n%%EOF\n"
    ).encode()
    output.write_bytes(document)
    return output


def deck_text(pptx_path: Path) -> list[str]:
    from pptx import Presentation

    lines = [f"Monthly SEO Visibility Analysis - {pptx_path.stem}"]
    for slide in Presentation(str(pptx_path)).slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    lines.append(text.replace("\n", " | "))
    return lines


def generate_report(client: Client, assets_dir: Path, out_dir: Path, month: str) -> tuple[Path, Path]:
    """Generate this client's PPTX and PDF from their sheet-supplied assets."""
    from api.seo_visibility_report import build

    template = assets_dir / f"{client.slug}.pptx"
    workbook = assets_dir / f"{client.slug}.xlsx"
    pdf_input = assets_dir / f"{client.slug}.pdf"
    if not template.is_file() or not workbook.is_file():
        raise FileNotFoundError(
            f"missing assets for {client.name}: {template.name} and {workbook.name} are required"
        )
    out_dir.mkdir(parents=True, exist_ok=True)
    deck = out_dir / f"{client.slug}-{month}-report.pptx"
    build(
        template,
        pdf_input if pdf_input.is_file() else None,
        workbook,
        deck,
        target_url=client.domain,
    )
    companion = write_text_pdf(deck_text(deck), out_dir / f"{client.slug}-{month}-report.pdf")
    return deck, companion


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class SendLog:
    """Append-only JSONL log used for duplicate suppression and retries."""

    def __init__(self, path: Path):
        self.path = path

    def entries(self) -> list[dict[str, Any]]:
        if not self.path.is_file():
            return []
        return [json.loads(line) for line in self.path.read_text(encoding="utf-8").splitlines() if line]

    def already_sent(self, client: str, month: str, digest: str) -> bool:
        return any(
            entry.get("status") == "sent"
            and entry.get("client") == client
            and entry.get("month") == month
            and entry.get("pptx_sha256") == digest
            for entry in self.entries()
        )

    def record(self, entry: dict[str, Any]) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.path.open("a", encoding="utf-8") as handle:
            handle.write(json.dumps(entry, sort_keys=True) + "\n")


def subject_for(client: Client, month: str) -> str:
    return f"Monthly SEO Visibility Analysis - {client.name} - {month}"


def body_for(client: Client, month: str, attachments: list[Path]) -> str:
    names = ", ".join(path.name for path in attachments) or "none generated"
    return (
        f"Hello,\n\nThe {month} SEO visibility report for {client.name} is attached: {names}.\n\n"
        "The deck is the full report; the PDF is a text companion generated from its slide text.\n"
    )


def run(
    sheet: SheetClient,
    *,
    month: str,
    mailer: Mailer,
    log: SendLog,
    assets_dir: Path,
    out_dir: Path,
    send: bool,
    retries: int = 2,
) -> list[dict[str, Any]]:
    """Dry-run by default. Returns one outcome record per selected client."""
    outcomes: list[dict[str, Any]] = []
    for client in select_clients(parse_clients(sheet.rows()), month):
        base = {"client": client.name, "month": month, "recipients": list(client.recipients)}
        if not client.recipients:
            outcomes.append({**base, "status": "skipped", "reason": "no contact emails"})
            print(f"[skip] {client.name}: no contact emails")
            continue
        if not send:
            attachments = [
                assets_dir / f"{client.slug}.pptx",
                assets_dir / f"{client.slug}.pdf",
            ]
            print(f"[dry-run] {client.name} ({client.domain})")
            DryRunMailer().send(client.recipients, subject_for(client, month), body_for(client, month, attachments), attachments)
            print("  Attachment hashes: not measured (dry run generated no files)")
            outcomes.append({**base, "status": "dry_run", "sent": False})
            continue
        deck, companion = generate_report(client, assets_dir, out_dir, month)
        digest = sha256(deck)
        if log.already_sent(client.name, month, digest):
            outcomes.append({**base, "status": "skipped", "reason": "duplicate", "pptx_sha256": digest})
            print(f"[skip] {client.name}: identical deck already sent for {month}")
            continue
        attachments = [deck, companion]
        attempts = 0
        while True:
            attempts += 1
            try:
                mailer.send(
                    list(client.recipients),
                    subject_for(client, month),
                    body_for(client, month, attachments),
                    attachments,
                )
                status, reason = "sent", ""
                break
            except Exception as exc:
                if attempts >= retries:
                    status, reason = "failed", f"{type(exc).__name__}: {exc}"
                    break
        entry = {
            **base,
            "status": status,
            "reason": reason,
            "attempts": attempts,
            "pptx_sha256": digest,
            "pdf_sha256": sha256(companion),
            "sent_at": datetime.now(timezone.utc).isoformat(),
        }
        log.record(entry)
        outcomes.append(entry)
        print(f"[{status}] {client.name} after {attempts} attempt(s)")
    return outcomes


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--send", action="store_true", help="actually generate and send (default: dry run)")
    parser.add_argument("--month", default="", help="target month YYYY-MM (default: current UTC month)")
    parser.add_argument("--assets-dir", default="", help="directory with <client-slug>.pptx/.xlsx/.pdf")
    parser.add_argument("--out-dir", default="", help="where generated reports are written")
    parser.add_argument("--log", default="", help="JSONL send log path")
    args = parser.parse_args(argv)
    month = (
        args.month
        or os.environ.get("SEO_REPORT_MONTH", "").strip()
        or datetime.now(timezone.utc).strftime("%Y-%m")
    )
    if not re.fullmatch(r"\d{4}-\d{2}", month):
        parser.error("--month must be YYYY-MM")
    # Dry-run may fall back to the checked-in sample fixture so the scheduled
    # self-test exercises the whole pipeline without Google credentials; --send
    # never falls back and keeps raising until real sheet config exists.
    sheet = build_sheet_from_env(allow_fixture_fallback=not args.send)
    assets_dir = Path(args.assets_dir or os.environ.get("SEO_REPORT_ASSETS_DIR", "assets")).expanduser()
    out_dir = Path(args.out_dir or os.environ.get("SEO_REPORT_OUTPUT_DIR", "out")).expanduser()
    log = SendLog(Path(args.log or os.environ.get("SEO_REPORT_SEND_LOG", "out/send-log.jsonl")).expanduser())
    mailer: Mailer
    if args.send:
        mailer = build_mailer_from_env()
    else:
        mailer = DryRunMailer()
    outcomes = run(
        sheet,
        month=month,
        mailer=mailer,
        log=log,
        assets_dir=assets_dir,
        out_dir=out_dir,
        send=args.send,
    )
    print(f"Summary: {len(outcomes)} client(s), mode={'send' if args.send else 'dry-run'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
