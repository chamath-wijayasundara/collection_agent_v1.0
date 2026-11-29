"""Human-review decision (brief section 5): deterministic, table-driven and traceable.

Every rule that fires adds a reason code. Human review is needed if any fired rule requires it.
"""
from __future__ import annotations

from .config import Settings
from .models import Decision, Invoice, MatchResult, ResponseAnalysis, Stage

# classification -> (reason code, needs review, explanation)
CLASS_RULES: dict[str, tuple[str, bool, str]] = {
    "PAYMENT_PROMISED": ("PAYMENT_PROMISED", True, "Customer promised payment; verify the date before any reminder"),
    "PAYMENT_MADE": ("PAYMENT_CLAIMED", True, "Customer says it is paid; reconcile before contacting"),
    "PARTIAL_PAYMENT": ("PARTIAL_PAYMENT", True, "Part payment reported; confirm the remaining balance"),
    "DISPUTE_QUERY": ("DISPUTE", True, "Customer disputes or queries the invoice"),
    "DOC_REQUEST": ("DOC_REQUEST", True, "Customer asked for documents; attach them before replying"),
    "OOO_BOUNCE_INVALID": ("CONTACT_UNAVAILABLE", True, "Recipient cannot act (out-of-office/bounce); find an alternate contact"),
    "UNCLEAR": ("UNCLEAR_INTENT", True, "Reply intent is unclear"),
}


def decide(invoice: Invoice, match: MatchResult, analysis: ResponseAnalysis | None, cfg: Settings) -> Decision:
    codes: list[str] = []
    reasons: list[str] = []
    review = False

    def fire(code: str, needs_review: bool, why: str) -> None:
        nonlocal review
        codes.append(code)
        reasons.append(why)
        review = review or needs_review

    if not invoice.email_valid:
        fire("INVALID_CONTACT", True, f"Customer email {invoice.customer_email!r} is missing or invalid")

    if analysis is None:
        pass
    elif analysis.classification == "NO_MEANINGFUL_RESPONSE":
        if analysis.confidence >= cfg.irrelevant_confidence and match.confidence == "high":
            fire("IRRELEVANT_REPLY", False, "Reply does not address payment or invoice status; reminder flow continues")
        else:
            fire("UNCLEAR_INTENT", True, "Reply looks irrelevant but confidence is too low to ignore it")
    else:
        code, needs, why = CLASS_RULES[analysis.classification]
        fire(code, needs, why)
        if analysis.confidence < cfg.review_confidence and code != "UNCLEAR_INTENT":
            fire("LOW_CONFIDENCE", True, f"Classification confidence {analysis.confidence:.2f} < {cfg.review_confidence}")

    if match.confidence == "low":
        fire("UNVERIFIED_MATCH", True, "A possibly related email could not be tied to this invoice with confidence")
    if invoice.duplicate_conflict:
        fire("DUPLICATE_CONFLICT", True, "Another AR row has the same invoice number with different values")
    if cfg.review_on_open_credit and invoice.open_credits:
        fire("OPEN_CREDIT", True, f"Customer has open credit memo(s) {', '.join(invoice.open_credits)} "
                                  f"({invoice.open_credit_amount:,.2f}); offset may apply")
    if not invoice.customer_name:
        fire("MISSING_CUSTOMER_NAME", True, "Customer name is blank")
    if (cfg.escalation_review_amount is not None and invoice.stage is Stage.ESCALATION
            and invoice.amount >= cfg.escalation_review_amount):
        fire("HIGH_VALUE_ESCALATION", True, f"Escalation of {invoice.amount:,.2f} needs sign-off")

    if not codes:
        fire("NO_RESPONSE_AUTO_SEND", False, "No customer response; eligible for the next reminder stage")
    return Decision(human_review=review, reason_codes=codes, reason="; ".join(reasons))
