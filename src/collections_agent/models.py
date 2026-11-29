"""Typed records passed between pipeline steps."""
from __future__ import annotations

from datetime import date, datetime
from enum import Enum
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field


class Stage(str, Enum):
    INITIAL = "INITIAL"
    R1 = "R1"
    R2 = "R2"
    R3 = "R3"
    ESCALATION = "ESCALATION"

    @property
    def label(self) -> str:
        return STAGE_LABELS[self]


STAGE_LABELS = {
    Stage.INITIAL: "Initial Reminder",
    Stage.R1: "1st Reminder",
    Stage.R2: "2nd Reminder",
    Stage.R3: "3rd Reminder",
    Stage.ESCALATION: "Escalation",
}


class Action(str, Enum):
    SENT = "SENT"
    DRAFTED = "DRAFTED"
    IGNORED = "IGNORED"
    FAILED = "FAILED"


class Invoice(BaseModel):
    source_row: int
    customer_name: str | None
    customer_email: str | None
    document_number: str
    amount: float
    issue_date: date | None
    due_date: date
    aging_days: int
    stage: Stage | None = None
    email_valid: bool = True
    open_credits: list[str] = Field(default_factory=list)  # credit memo numbers for the same customer
    open_credit_amount: float = 0.0
    duplicate_conflict: bool = False


class EmailMessage(BaseModel):
    model_config = ConfigDict(populate_by_name=True)

    message_id: str
    thread_id: str | None = None
    sender: str = Field(alias="from")
    to: list[str] = Field(default_factory=list)
    subject: str = ""
    body: str = ""
    received_at: datetime
    in_reply_to: str | None = None


ReplyClass = Literal[
    "PAYMENT_PROMISED",
    "PAYMENT_MADE",
    "PARTIAL_PAYMENT",
    "DISPUTE_QUERY",
    "DOC_REQUEST",
    "OOO_BOUNCE_INVALID",
    "NO_MEANINGFUL_RESPONSE",
    "UNCLEAR",
]


class ResponseAnalysis(BaseModel):
    """What the analyzer (LLM or rules) returns for one invoice's matched replies."""

    classification: ReplyClass = Field(description="Type of the most recent relevant customer reply.")
    confidence: float = Field(ge=0, le=1, description="0-1 confidence in the classification.")
    summary: str = Field(description="At most two sentences, business tone, for an AR reviewer.")
    key_reason: str | None = Field(default=None, description="The customer's main reason or point.")
    promised_payment_date: date | None = Field(default=None, description="ISO date if a payment date is given.")
    amount_mentioned: float | None = Field(default=None, description="Amount the customer mentions, if any.")
    dispute_details: str | None = Field(default=None, description="What is disputed or queried, if anything.")
    requested_action: str | None = Field(default=None, description="What the customer asks us to do, if anything.")
    refers_to_other_invoices: list[str] = Field(default_factory=list, description="Other document numbers mentioned.")
    evidence_quote: str = Field(description="A short verbatim quote from the customer's message supporting the class.")


class MatchResult(BaseModel):
    messages: list[EmailMessage] = Field(default_factory=list)  # oldest first
    confidence: Literal["none", "high", "low"] = "none"
    reasons: list[str] = Field(default_factory=list)


class Decision(BaseModel):
    human_review: bool
    reason_codes: list[str]
    reason: str


class ActionResult(BaseModel):
    action: Action
    detail: str = ""
    artifact: str | None = None
