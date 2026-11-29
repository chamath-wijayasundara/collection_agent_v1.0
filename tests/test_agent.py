"""AgentAnalyzer without a live model: the compiled graph is replaced by a fake that calls the real tools."""
import json
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date

from langchain_core.language_models.fake_chat_models import FakeListChatModel

from collections_agent.agent import AgentAnalyzer
from collections_agent.ingest import load_ar
from collections_agent.mailbox import MockMailbox
from collections_agent.matching import match_replies

from .conftest import DATASET, INBOX

AS_OF = date(2026, 3, 25)


class _FakeGraph:
    """Mimics the agent loop: calls search_mailbox for the invoice, then answers with a quote from what it read."""

    def __init__(self, analyzer):
        self.analyzer = analyzer

    def invoke(self, state, config=None):
        task = state["messages"][0]["content"]
        doc = task.split("invoice ", 1)[1].split(" ", 1)[0]
        found = json.loads(self.analyzer.tools[0].invoke({"document_number": doc}))
        time.sleep(0.05)  # let other threads interleave, as real model calls do
        body = found["messages"][-1]["body"]
        quote = " ".join(body.split())[:40]
        return {"structured_response": {"classification": "DISPUTE_QUERY", "confidence": 0.9, "summary": doc,
                                        "evidence_quote": quote}}


def test_agent_grounding_is_per_call_under_concurrency():
    invoices = load_ar(DATASET).invoices
    by_doc = {i.document_number: i for i in invoices}
    messages = MockMailbox(INBOX).list_messages()
    analyzer = AgentAnalyzer(messages, invoices, AS_OF, chat_model=FakeListChatModel(responses=["unused"]))
    analyzer.graph = _FakeGraph(analyzer)
    docs = ["INV-2026-10010", "INV-2026-10014", "INV-2026-10108", "INV-2026-10137", "INV-2026-10185", "INV-2026-10199"] * 3

    def one(doc):
        inv = by_doc[doc]
        return analyzer.analyze(inv, match_replies(inv, messages, AS_OF).messages)

    with ThreadPoolExecutor(max_workers=8) as pool:
        results = list(pool.map(one, docs))
    assert all(r.classification == "DISPUTE_QUERY" for r in results), [r.summary for r in results]
    assert [r.summary for r in results] == docs


def test_agent_tools():
    invoices = load_ar(DATASET).invoices
    messages = MockMailbox(INBOX).list_messages()
    analyzer = AgentAnalyzer(messages, invoices, AS_OF, chat_model=FakeListChatModel(responses=["unused"]))
    search, thread, open_items = analyzer.tools
    assert json.loads(search.invoke({"document_number": "INV-2026-10199"}))["match_confidence"] == "high"
    assert "error" in json.loads(search.invoke({"document_number": "INV-9"}))
    assert len(json.loads(thread.invoke({"thread_id": "t-10199"}))) == 2
    items = json.loads(open_items.invoke({"customer_email": "ar@keystonehealthholdings.example.com"}))
    assert items["credit_memos"] == ["CRD-2026-10009"]
