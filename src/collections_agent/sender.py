"""Send / draft adapters and the idempotency log (brief section 6, "do not send real emails").

TestModeSender writes RFC 822 .eml files: outbox/sent/ for mail that would be sent, outbox/drafts/ for
review drafts. SmtpSender exists for production and is only used when TEST_MODE is off.
"""
from __future__ import annotations

import json
import smtplib
from datetime import date
from email.message import EmailMessage as MimeMessage
from email.utils import format_datetime
from datetime import datetime, time, timezone
from pathlib import Path

from .composer import ComposedEmail
from .config import Settings
from .models import Stage


def message_id(email: ComposedEmail, as_of: date) -> str:
    return f"<{email.document_number}.{email.stage.value}.{as_of:%Y%m%d}@collections.example.com>"


def to_mime(email: ComposedEmail, cfg: Settings, as_of: date, *, draft: bool) -> MimeMessage:
    msg = MimeMessage()
    msg["From"] = f"{cfg.sender_name} <{cfg.sender_email}>"
    msg["To"] = email.to
    msg["Subject"] = email.subject
    msg["Date"] = format_datetime(datetime.combine(as_of, time(9, 0), tzinfo=timezone.utc))
    msg["Message-ID"] = message_id(email, as_of)
    msg["X-Collections-Stage"] = email.stage.label
    msg["X-Collections-Invoice"] = email.document_number
    if draft:
        msg["X-Unsent"] = "1"  # opens as an editable draft in Outlook / Apple Mail
        for i, note in enumerate(email.reviewer_notes, 1):
            msg[f"X-Review-Note-{i}"] = note.replace("\n", " ")[:900]
    msg.set_content(email.body)
    return msg


class TestModeSender:
    def __init__(self, outbox: Path, cfg: Settings):
        self.outbox, self.cfg = Path(outbox), cfg

    def _write(self, folder: str, email: ComposedEmail, as_of: date, draft: bool) -> str:
        path = self.outbox / folder / f"{email.document_number}_{email.stage.value}.eml"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(bytes(to_mime(email, self.cfg, as_of, draft=draft)))
        return str(path)

    def send(self, email: ComposedEmail, as_of: date) -> str:
        return self._write("sent", email, as_of, draft=False)

    def draft(self, email: ComposedEmail, as_of: date) -> str:
        return self._write("drafts", email, as_of, draft=True)


class SmtpSender(TestModeSender):
    """Production path: sends through SMTP; drafts are still written locally for review tooling."""

    def __init__(self, outbox: Path, cfg: Settings, host: str, port: int = 587, user: str | None = None,
                 password: str | None = None):
        super().__init__(outbox, cfg)
        self.host, self.port, self.user, self.password = host, port, user, password

    def send(self, email: ComposedEmail, as_of: date) -> str:
        with smtplib.SMTP(self.host, self.port, timeout=30) as smtp:
            smtp.starttls()
            if self.user:
                smtp.login(self.user, self.password or "")
            smtp.send_message(to_mime(email, self.cfg, as_of, draft=False))
        return f"smtp://{self.host}"


class SendLog:
    """Idempotency: one send per (invoice, stage); escalations at most once per cooldown window."""

    def __init__(self, path: Path, cooldown_days: int):
        self.path, self.cooldown = Path(path), cooldown_days
        self.data: dict[str, dict[str, str]] = json.loads(self.path.read_text()) if self.path.exists() else {}

    def blocked(self, doc: str, stage: Stage, as_of: date) -> str | None:
        last = self.data.get(doc, {}).get(stage.value)
        if last is None:
            return None
        last_date = date.fromisoformat(last)
        if stage is Stage.ESCALATION:
            if (as_of - last_date).days < self.cooldown:
                return f"Escalation already sent on {last_date}; cooldown is {self.cooldown} days"
            return None
        return f"{stage.label} already sent on {last_date}"

    def record(self, doc: str, stage: Stage, as_of: date) -> None:
        self.data.setdefault(doc, {})[stage.value] = as_of.isoformat()

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(json.dumps(self.data, indent=2, sort_keys=True))
