import re
from datetime import date, datetime, timezone

import pytest

from collections_agent.analysis import LLMAnalyzer, RuleBasedAnalyzer, extract_date, quote_is_grounded
from collections_agent.ingest import load_ar
from collections_agent.mailbox import MockMailbox
from collections_agent.matching import match_replies
from collections_agent.models import EmailMessage, ResponseAnalysis

from .conftest import INBOX

AS_OF = date(2026, 3, 25)


@pytest.fixture(scope="module")
def world(dataset):
    result = load_ar(dataset)
    return {i.document_number: i for i in result.invoices}, MockMailbox(INBOX).list_messages()


def test_inbox_is_consistent_with_dataset(world):
    invoices, messages = world
    assert len(messages) == 18
    for m in messages:
        for doc in re.findall(r"INV-\d{4}-\d{5}", m.subject + m.body):
            assert doc in invoices, f"{m.message_id} references unknown {doc}"


@pytest.mark.parametrize("doc,confidence,count", [
    ("INV-2026-10010", "high", 1),
    ("INV-2026-10178", "high", 1),   # bounce matched via quoted recipient
    ("INV-2026-10001", "high", 1),   # doc only in body
    ("INV-2026-10012", "high", 1),   # one message covers two invoices
    ("INV-2026-10037", "high", 1),
    ("INV-2026-10199", "high", 2),   # thread of two
    ("INV-2026-10008", "none", 0),   # reply dated after the As Of Date
    ("INV-2026-10266", "low", 1),    # doc number from an unknown domain
    ("INV-2026-10021", "low", 1),    # Lumen Pharma statement request names no invoice
    ("INV-2026-10054", "none", 0),   # same customer as m11 but that email names other invoices
    ("INV-2026-10204", "none", 0),
])
def test_matching(world, doc, confidence, count):
    invoices, messages = world
    result = match_replies(invoices[doc], messages, AS_OF)
    assert (result.confidence, len(result.messages)) == (confidence, count)


@pytest.mark.parametrize("doc,expected", [
    ("INV-2026-10010", "PAYMENT_PROMISED"),
    ("INV-2026-10145", "OOO_BOUNCE_INVALID"),
    ("INV-2026-10014", "PAYMENT_MADE"),
    ("INV-2026-10108", "DISPUTE_QUERY"),
    ("INV-2026-10137", "DOC_REQUEST"),
    ("INV-2026-10199", "DISPUTE_QUERY"),
    ("INV-2026-10118", "NO_MEANINGFUL_RESPONSE"),
    ("INV-2026-10178", "OOO_BOUNCE_INVALID"),
    ("INV-2026-10185", "PARTIAL_PAYMENT"),
    ("INV-2026-10001", "PAYMENT_PROMISED"),
    ("INV-2026-10012", "PAYMENT_MADE"),
    ("INV-2026-10005", "UNCLEAR"),
    ("INV-2026-10024", "DOC_REQUEST"),
])
def test_rule_analyzer(world, doc, expected):
    invoices, messages = world
    match = match_replies(invoices[doc], messages, AS_OF)
    analysis = RuleBasedAnalyzer().analyze(invoices[doc], match.messages)
    assert analysis.classification == expected
    assert quote_is_grounded(analysis.evidence_quote, match.messages)


def test_rule_analyzer_extracts_details(world):
    invoices, messages = world
    a = RuleBasedAnalyzer()
    def run(doc):
        return a.analyze(invoices[doc], match_replies(invoices[doc], messages, AS_OF).messages)
    assert run("INV-2026-10010").promised_payment_date == date(2026, 3, 30)
    partial = run("INV-2026-10185")
    assert partial.amount_mentioned == 2000.0 and partial.promised_payment_date == date(2026, 4, 15)
    thread = run("INV-2026-10199")
    assert "Earlier" in thread.summary and "promised" in thread.summary.lower()


def test_extract_date_variants():
    ref = datetime(2026, 3, 20, tzinfo=timezone.utc)
    assert extract_date("by 20 March", ref) == date(2026, 3, 20)
    assert extract_date("on April 2nd, 2026", ref) == date(2026, 4, 2)
    assert extract_date("2026-04-15", ref) == date(2026, 4, 15)
    assert extract_date("no date here", ref) is None


class _FakeStructured:
    def __init__(self, outputs):
        self.outputs, self.calls = list(outputs), 0

    def invoke(self, _prompt):
        self.calls += 1
        out = self.outputs.pop(0)
        if isinstance(out, Exception):
            raise out
        return out


class _FakeModel:
    def __init__(self, outputs):
        self.structured = _FakeStructured(outputs)

    def with_structured_output(self, _schema):
        return self.structured


def _msg(body):
    return [EmailMessage.model_validate({"message_id": "x", "from": "a@b.example.com", "subject": "s", "body": body,
                                         "received_at": "2026-03-20T00:00:00+00:00"})]


def _analysis(**kw):
    base = dict(classification="PAYMENT_PROMISED", confidence=0.9, summary="Will pay", evidence_quote="we will pay")
    return ResponseAnalysis(**{**base, **kw})


def test_llm_analyzer_returns_grounded_result(world):
    invoices, _ = world
    analyzer = LLMAnalyzer(chat_model=_FakeModel([_analysis()]))
    assert analyzer.analyze(invoices["INV-2026-10010"], _msg("Hi, we will pay next week.")).classification == "PAYMENT_PROMISED"


def test_llm_analyzer_ungrounded_quote_becomes_unclear(world):
    invoices, _ = world
    analyzer = LLMAnalyzer(chat_model=_FakeModel([_analysis(evidence_quote="invented text")]))
    assert analyzer.analyze(invoices["INV-2026-10010"], _msg("Hi, we will pay next week.")).classification == "UNCLEAR"


class _AuthError(Exception):
    status_code = 401


def test_llm_auth_error_opens_circuit_and_hides_details(world):
    invoices, _ = world
    model = _FakeModel([_AuthError("Incorrect API key provided: sk-proj-****1iYA")])
    analyzer = LLMAnalyzer(chat_model=model)
    first = analyzer.analyze(invoices["INV-2026-10010"], _msg("x"))
    second = analyzer.analyze(invoices["INV-2026-10014"], _msg("y"))
    assert first.classification == second.classification == "UNCLEAR"
    assert model.structured.calls == 1  # no retry, no further calls
    assert "sk-" not in first.summary and "authentication failed" in first.summary


def test_llm_analyzer_retries_then_fails_safe(world):
    invoices, _ = world
    model = _FakeModel([RuntimeError("boom"), RuntimeError("boom again")])
    result = LLMAnalyzer(chat_model=model).analyze(invoices["INV-2026-10010"], _msg("anything"))
    assert result.classification == "UNCLEAR" and model.structured.calls == 2
