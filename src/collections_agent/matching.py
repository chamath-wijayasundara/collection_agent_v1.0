"""Deterministic reply-to-invoice matching (brief section 4, "enough context to reliably associate").

Score per message:
  document number in subject +3, in body +2
  sender is the customer address +2 (same domain +1)
  customer address quoted in the body +2 (bounce notices quote the failed recipient)
  in-reply-to one of our reminder Message-IDs for this invoice +3
Messages after the As Of Date or before the invoice issue date are skipped.
score >= threshold AND at least one sender/thread signal -> high-confidence match
(a document number alone, from an unknown address, is never enough).
Lower-scoring messages that still relate (doc number from an unknown sender, or a message from the
customer that names no document at all) are kept as low-confidence context, which forces review.
"""
from __future__ import annotations

import re
from datetime import date

from .models import EmailMessage, Invoice, MatchResult

DOC_RE = re.compile(r"\b(?:INV|CRD|DBM|CM|DM)-\d{4}-\d{4,6}\b", re.I)


def _domain(address: str | None) -> str:
    return address.rsplit("@", 1)[-1].lower() if address and "@" in address else ""


def _sender_address(sender: str) -> str:
    m = re.search(r"<([^>]+)>", sender)
    return (m.group(1) if m else sender).strip().lower()


def score_message(invoice: Invoice, msg: EmailMessage) -> tuple[int, list[str], bool]:
    """Returns (score, reasons, mentions_any_document)."""
    doc = invoice.document_number.upper()
    subject, body = msg.subject.upper(), msg.body.upper()
    sender = _sender_address(msg.sender)
    email = (invoice.customer_email or "").lower()
    score, reasons = 0, []
    if doc in subject:
        score += 3
        reasons.append("doc number in subject")
    if doc in body:
        score += 2
        reasons.append("doc number in body")
    if email and sender == email:
        score += 2
        reasons.append("from customer address")
    elif email and _domain(sender) == _domain(email):
        score += 1
        reasons.append("from customer domain")
    elif email and email in msg.body.lower():
        score += 2
        reasons.append("customer address quoted in body")
    if msg.in_reply_to and msg.in_reply_to.startswith(f"<{doc}."):
        score += 3
        reasons.append("reply to our reminder")
    mentions = bool(DOC_RE.search(msg.subject) or DOC_RE.search(msg.body))
    return score, reasons, mentions


def match_replies(invoice: Invoice, messages: list[EmailMessage], as_of: date, threshold: int = 4) -> MatchResult:
    high: list[EmailMessage] = []
    low: list[EmailMessage] = []
    reasons: list[str] = []
    email = (invoice.customer_email or "").lower()
    for msg in messages:
        received = msg.received_at.date()
        if received > as_of:
            continue  # not yet received as of the run date
        if invoice.issue_date and received < invoice.issue_date:
            continue
        score, why, mentions_doc = score_message(invoice, msg)
        sender_signal = any(r.startswith(("from customer", "customer address", "reply to our")) for r in why)
        if score >= threshold and sender_signal:
            high.append(msg)
            reasons.append(f"{msg.message_id}: {', '.join(why)} (score {score})")
        elif invoice.document_number in (msg.subject + msg.body).upper():
            low.append(msg)
            reasons.append(f"{msg.message_id}: doc number but unverified sender (score {score})")
        elif email and _domain(_sender_address(msg.sender)) == _domain(email) and not mentions_doc:
            low.append(msg)
            reasons.append(f"{msg.message_id}: customer message naming no document (score {score})")
    if high:
        return MatchResult(messages=sorted(high, key=lambda m: m.received_at), confidence="high", reasons=reasons)
    if low:
        return MatchResult(messages=sorted(low, key=lambda m: m.received_at), confidence="low", reasons=reasons)
    return MatchResult()
