"""Tool-calling variant of the reply analysis: a LangChain agent (langchain.agents.create_agent).

The agent gets the invoice facts and decides which tools to call to gather context: the mailbox search
(deterministic matcher), whole threads, and the customer's other open items (credit memos, other invoices).
Its final answer is forced into ResponseAnalysis via response_format. It still never decides the review flag.
"""
from __future__ import annotations

import json
import logging
import threading
from datetime import date

from langchain.agents import create_agent
from langchain.agents.structured_output import ToolStrategy
from langchain_core.tools import tool

from .analysis import SYSTEM_PROMPT, build_chat_model, describe_error, ground, unclear
from .matching import match_replies
from .models import EmailMessage, Invoice, ResponseAnalysis

log = logging.getLogger(__name__)

AGENT_PROMPT = SYSTEM_PROMPT + """

You have tools. Always call search_mailbox for the invoice first. Use get_thread when a message is part of a
longer conversation, and get_customer_open_items when the reply mentions other invoices, credits or payments.
Then return your analysis."""


def _msg_view(m: EmailMessage) -> dict:
    return {"message_id": m.message_id, "thread_id": m.thread_id, "from": m.sender, "date": m.received_at.isoformat(),
            "subject": m.subject, "body": m.body}


class AgentAnalyzer:
    name = "agent"

    def __init__(self, messages: list[EmailMessage], invoices: list[Invoice], as_of: date,
                 model: str | None = None, chat_model=None, threshold: int = 4, timeout_s: float = 60.0):
        self.messages, self.as_of, self.threshold = messages, as_of, threshold
        self.by_doc = {i.document_number: i for i in invoices}
        self.by_customer: dict[str, list[Invoice]] = {}
        for i in invoices:
            self.by_customer.setdefault(i.customer_email or "", []).append(i)
        # Per-thread record of the emails the tools showed the model in the current analyze() call; the pipeline
        # runs one shared analyzer on several threads, so this must never be instance-wide state.
        self._local = threading.local()

        @tool
        def search_mailbox(document_number: str) -> str:
            """Find customer emails related to an invoice number (matched on number, sender and thread)."""
            inv = self.by_doc.get(document_number.strip().upper())
            if inv is None:
                return json.dumps({"error": f"unknown invoice {document_number}"})
            result = match_replies(inv, self.messages, self.as_of, self.threshold)
            self._seen().extend(result.messages)
            return json.dumps({"match_confidence": result.confidence, "messages": [_msg_view(m) for m in result.messages]})

        @tool
        def get_thread(thread_id: str) -> str:
            """Return every message in a thread, oldest first."""
            thread = sorted((m for m in self.messages if m.thread_id == thread_id and m.received_at.date() <= self.as_of),
                            key=lambda m: m.received_at)
            self._seen().extend(thread)
            return json.dumps([_msg_view(m) for m in thread])

        @tool
        def get_customer_open_items(customer_email: str) -> str:
            """List the customer's open invoices (number, amount, due date, aging) and open credit memos."""
            items = self.by_customer.get(customer_email.strip().lower(), [])
            credits = sorted({c for i in items for c in i.open_credits})
            return json.dumps({"invoices": [{"document_number": i.document_number, "amount": i.amount,
                                             "due_date": str(i.due_date), "aging_days": i.aging_days} for i in items],
                               "credit_memos": credits})

        self.tools = [search_mailbox, get_thread, get_customer_open_items]
        self.graph = create_agent(
            chat_model or build_chat_model(model or "gpt-6-luna", timeout_s),
            tools=self.tools,
            system_prompt=AGENT_PROMPT,
            response_format=ToolStrategy(ResponseAnalysis),
        )

    def _seen(self) -> list[EmailMessage]:
        if not hasattr(self._local, "seen"):
            self._local.seen = []
        return self._local.seen

    def analyze(self, invoice: Invoice, messages: list[EmailMessage]) -> ResponseAnalysis:
        self._local.seen = list(messages)
        task = (f"Analyse customer replies for invoice {invoice.document_number} "
                f"(customer {invoice.customer_name} <{invoice.customer_email}>, amount {invoice.amount:,.2f}, "
                f"due {invoice.due_date}, {invoice.aging_days} days overdue).")
        try:
            state = self.graph.invoke({"messages": [{"role": "user", "content": task}]},
                                      config={"recursion_limit": 12})
            result = state.get("structured_response")
            if result is None:
                return unclear("agent returned no structured answer")
            if isinstance(result, dict):
                result = ResponseAnalysis.model_validate(result)
            return ground(result, self._seen())
        except Exception as exc:  # noqa: BLE001
            label, _ = describe_error(exc)
            log.warning("Agent analysis failed for %s: %s", invoice.document_number, label)
            return unclear(f"agent error ({label})")
