"""Run settings. Every business threshold lives here so the policy stays reviewable."""
from __future__ import annotations

import os
from dataclasses import dataclass
from datetime import date
from pathlib import Path


@dataclass
class Settings:
    input_path: Path = Path("docs/Collection Email Automation Synthetic Data.xlsx")
    inbox_path: Path = Path("data/mock_inbox.json")
    output_dir: Path = Path("outputs")
    state_dir: Path = Path("state")
    as_of: date | None = None  # None -> Controls!B2 ("As Of Date")

    # Safety: TEST_MODE never contacts a mail server; "sent" mail is written to outbox/sent/.
    test_mode: bool = True

    # Reply analysis: "auto" uses the LLM when OPENAI_API_KEY is set, else the offline rule analyzer.
    analyzer: str = "auto"  # auto | llm | agent | rules
    model: str = os.getenv("COLLECTIONS_MODEL", "gpt-6-luna")
    llm_max_concurrency: int = 8
    llm_timeout_s: float = 60.0

    # Matching and decision thresholds.
    match_threshold: int = 4
    review_confidence: float = 0.7  # below this any classification goes to review
    irrelevant_confidence: float = 0.8  # "no meaningful response" auto-continues only above this
    review_on_open_credit: bool = True  # customer has an open credit memo -> review before dunning
    escalation_review_amount: float | None = None  # e.g. 20000 -> high-value escalations need sign-off
    escalation_cooldown_days: int = 7  # escalation (>10 days) re-qualifies daily; send at most once per N days

    # Email identity.
    sender_name: str = "Accounts Receivable Team"
    company_name: str = "Example Corp"
    sender_email: str = "ar@examplecorp.example.com"
    contact_phone: str = "+1 (555) 010-0000"
