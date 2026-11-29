"""Stage-appropriate email content (brief section 6). Fixed templates; tone is reviewable and deterministic.

Auto-sent mail is 100% template. Drafts add a short customer-facing context line derived from the
response analysis, plus reviewer-only notes that are never part of the customer text.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from jinja2 import Environment, StrictUndefined

from .config import Settings
from .models import Invoice, ResponseAnalysis, Stage

_env = Environment(undefined=StrictUndefined, autoescape=False, trim_blocks=True, lstrip_blocks=True)

SUBJECTS = {
    Stage.INITIAL: "Friendly reminder: invoice {{ doc }} is now overdue",
    Stage.R1: "Payment reminder: invoice {{ doc }}",
    Stage.R2: "Second reminder: invoice {{ doc }} is {{ aging }} days overdue",
    Stage.R3: "Final reminder: invoice {{ doc }} requires immediate attention",
    Stage.ESCALATION: "Escalation: invoice {{ doc }} is {{ aging }} days past due",
}

OPENINGS = {
    Stage.INITIAL: "This is a friendly reminder that the invoice below is now past its due date. "
                   "If payment is already on its way, please disregard this message.",
    Stage.R1: "We have not yet received payment for the invoice below and would be grateful if you could arrange it at your earliest convenience.",
    Stage.R2: "Our records show the invoice below remains unpaid. Please arrange payment, or let us know the date on which payment will be made.",
    Stage.R3: "Despite our previous reminders, the invoice below remains outstanding. Please arrange payment within 3 business days, "
              "or contact us immediately if there is any issue preventing payment.",
    Stage.ESCALATION: "The invoice below is now significantly overdue and has been escalated to our finance management team. "
                      "We value our relationship with you and would like to resolve this promptly. Please arrange payment "
                      "or contact us within 5 business days with a confirmed payment date. If we do not hear from you, "
                      "we may need to review the credit terms on your account.",
}

BODY = """Dear {{ name }},

{{ opening }}
{% if context %}

{{ context }}
{% endif %}

  Invoice number:     {{ doc }}
  Outstanding amount: {{ amount }}
  Due date:           {{ due }}
  Days overdue:       {{ aging }}

{% if stage == "ESCALATION" %}
If you believe this invoice has been paid or is incorrect, please reply with the payment details or the nature of the issue so we can resolve it quickly.
{% else %}
If you have already made this payment, please send us the remittance details so we can update our records.
{% endif %}

Kind regards,
{{ sender_name }}
{{ company }} | {{ sender_email }} | {{ phone }}
"""


def context_line(analysis: ResponseAnalysis | None) -> str:
    """Customer-facing acknowledgement of the latest reply; drafts only, a reviewer edits before release."""
    if analysis is None:
        return ""
    when = f" on {analysis.promised_payment_date:%d %B %Y}" if analysis.promised_payment_date else ""
    amount = f" of {analysis.amount_mentioned:,.2f}" if analysis.amount_mentioned else ""
    return {
        "PAYMENT_PROMISED": f"Thank you for letting us know that payment is planned{when}. Please treat this as a courtesy "
                            "note and disregard it if payment has already been released.",
        "PAYMENT_MADE": "Thank you for letting us know that this invoice has been paid. We have not yet been able to match the "
                        "payment; could you please share the remittance advice (payment date, amount and reference)?",
        "PARTIAL_PAYMENT": f"Thank you for your part payment{amount}. Please let us know when the remaining balance will be paid.",
        "DISPUTE_QUERY": "Thank you for raising your query about this invoice. Our team is reviewing it and will respond separately.",
        "DOC_REQUEST": "As requested, please find attached a copy of the invoice and the supporting documents.",
        "OOO_BOUNCE_INVALID": "",
        "UNCLEAR": "Thank you for your recent reply. To help us update our records, could you confirm the expected payment date?",
        "NO_MEANINGFUL_RESPONSE": "",
    }.get(analysis.classification, "")


@dataclass
class ComposedEmail:
    to: str
    subject: str
    body: str
    stage: Stage
    document_number: str
    reviewer_notes: list[str] = field(default_factory=list)


def compose(invoice: Invoice, cfg: Settings, analysis: ResponseAnalysis | None = None, *, draft: bool = False,
            reviewer_notes: list[str] | None = None) -> ComposedEmail:
    assert invoice.stage is not None, "only staged invoices get email"
    values = {
        "doc": invoice.document_number,
        "aging": invoice.aging_days,
        "name": invoice.customer_name or "Customer",
        "opening": OPENINGS[invoice.stage],
        "context": context_line(analysis) if draft else "",
        "amount": f"{invoice.amount:,.2f}",
        "due": f"{invoice.due_date:%d %B %Y}",
        "stage": invoice.stage.value,
        "sender_name": cfg.sender_name,
        "company": cfg.company_name,
        "sender_email": cfg.sender_email,
        "phone": cfg.contact_phone,
    }
    subject = _env.from_string(SUBJECTS[invoice.stage]).render(**values)
    body = _env.from_string(BODY).render(**values)
    notes = list(reviewer_notes or [])
    if draft and analysis is not None and analysis.classification == "DOC_REQUEST":
        notes.append("ATTACH the requested invoice copy / statement before sending.")
    return ComposedEmail(to=invoice.customer_email or "", subject=subject, body=body, stage=invoice.stage,
                         document_number=invoice.document_number, reviewer_notes=notes)
