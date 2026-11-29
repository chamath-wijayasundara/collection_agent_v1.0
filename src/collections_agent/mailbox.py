"""Mailbox access behind one small interface, so the mock inbox and a real Graph/Gmail adapter are interchangeable."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Protocol

from .models import EmailMessage


class MailboxProvider(Protocol):
    def list_messages(self) -> list[EmailMessage]: ...


class MockMailbox:
    """Reads a JSON list of messages (data/mock_inbox.json). Used for the assessment and tests."""

    def __init__(self, path: Path | str):
        self.path = Path(path)
        self._messages: list[EmailMessage] | None = None

    def list_messages(self) -> list[EmailMessage]:
        if self._messages is None:
            if not self.path.exists():
                self._messages = []
            else:
                payload = json.loads(self.path.read_text(encoding="utf-8"))
                self._messages = [EmailMessage.model_validate(m) for m in payload]
        return self._messages


class EmptyMailbox:
    def list_messages(self) -> list[EmailMessage]:
        return []
