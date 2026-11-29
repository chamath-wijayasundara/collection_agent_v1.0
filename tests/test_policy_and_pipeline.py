from collections import Counter
from datetime import date
from email import message_from_bytes
from pathlib import Path

import pytest

from collections_agent.analysis import RuleBasedAnalyzer
from collections_agent.config import Settings
from collections_agent.models import Invoice, MatchResult, ResponseAnalysis, Stage
from collections_agent.pipeline import run
from collections_agent.policy import decide

from .conftest import DATASET, INBOX


def _inv(**kw):
    base = dict(source_row=2, customer_name="Acme", customer_email="ar@acme.example.com", document_number="INV-1",
                amount=100.0, issue_date=None, due_date=date(2026, 3, 1), aging_days=24, stage=Stage.ESCALATION)
    return Invoice(**{**base, **kw})


def _a(cls, conf=0.9):
    return ResponseAnalysis(classification=cls, confidence=conf, summary="s", evidence_quote="q")


HIGH = MatchResult(confidence="high")


@pytest.mark.parametrize("cls,review,code", [
    ("PAYMENT_PROMISED", True, "PAYMENT_PROMISED"),
    ("PAYMENT_MADE", True, "PAYMENT_CLAIMED"),
    ("PARTIAL_PAYMENT", True, "PARTIAL_PAYMENT"),
    ("DISPUTE_QUERY", True, "DISPUTE"),
    ("DOC_REQUEST", True, "DOC_REQUEST"),
    ("OOO_BOUNCE_INVALID", True, "CONTACT_UNAVAILABLE"),
    ("UNCLEAR", True, "UNCLEAR_INTENT"),
    ("NO_MEANINGFUL_RESPONSE", False, "IRRELEVANT_REPLY"),
])
def test_policy_by_classification(cls, review, code):
    d = decide(_inv(), HIGH, _a(cls), Settings())
    assert d.human_review is review and d.reason_codes[0] == code


def test_policy_no_response_auto_sends():
    d = decide(_inv(), MatchResult(), None, Settings())
    assert (d.human_review, d.reason_codes) == (False, ["NO_RESPONSE_AUTO_SEND"])


def test_policy_guards():
    cfg = Settings()
    assert decide(_inv(), HIGH, _a("NO_MEANINGFUL_RESPONSE", 0.5), cfg).human_review  # irrelevant but unsure
    assert decide(_inv(), HIGH, _a("PAYMENT_PROMISED", 0.5), cfg).reason_codes == ["PAYMENT_PROMISED", "LOW_CONFIDENCE"]
    assert decide(_inv(), MatchResult(confidence="low"), _a("NO_MEANINGFUL_RESPONSE"), cfg).human_review
    assert decide(_inv(open_credits=["CRD-1"]), MatchResult(), None, cfg).reason_codes == ["OPEN_CREDIT"]
    assert not decide(_inv(open_credits=["CRD-1"]), MatchResult(), None, Settings(review_on_open_credit=False)).human_review
    assert decide(_inv(email_valid=False), MatchResult(), None, cfg).reason_codes == ["INVALID_CONTACT"]
    assert decide(_inv(customer_name=None), MatchResult(), None, cfg).human_review
    hv = Settings(escalation_review_amount=50)
    assert decide(_inv(), MatchResult(), None, hv).reason_codes == ["HIGH_VALUE_ESCALATION"]
    assert not decide(_inv(stage=Stage.R1), MatchResult(), None, hv).human_review


@pytest.fixture()
def result(tmp_path):
    cfg = Settings(input_path=DATASET, inbox_path=INBOX, output_dir=tmp_path / "out", state_dir=tmp_path / "state")
    return run(cfg, analyzer=RuleBasedAnalyzer()), cfg


def test_pipeline_end_to_end(result):
    res, _ = result
    recs = {r["document_number"]: r for r in res.records}
    assert len(res.records) == 300
    assert res.summary["stage_escalation"] == 202 and res.summary["stage_initial"] == 1

    expect = {
        "INV-2026-10204": ("SENT", "No"),       # initial, no response
        "INV-2026-10010": ("DRAFTED", "Yes"),   # promised
        "INV-2026-10145": ("DRAFTED", "Yes"),   # out of office
        "INV-2026-10014": ("DRAFTED", "Yes"),   # already paid
        "INV-2026-10199": ("DRAFTED", "Yes"),   # promise then dispute
        "INV-2026-10118": ("SENT", "No"),       # irrelevant reply -> continue
        "INV-2026-10152": ("DRAFTED", "Yes"),   # open credit memo
        "INV-2026-10259": ("SENT", "No"),
        "INV-2026-10008": ("SENT", "No"),       # reply after As Of Date ignored
        "INV-2026-10266": ("DRAFTED", "Yes"),   # unverified sender
        "INV-2026-10091": ("IGNORED", None),    # between stages
        "CRD-2026-10009": ("IGNORED", None),    # credit memo
    }
    for doc, (action, review) in expect.items():
        assert (recs[doc]["final_action"], recs[doc]["human_review_needed"]) == (action, review), doc

    # risk control: nothing that needs review was sent
    assert not [r for r in res.records if r["human_review_needed"] == "Yes" and r["final_action"] == "SENT"]
    actions = Counter(r["final_action"] for r in res.records)
    assert actions["IGNORED"] == 84 and actions["FAILED"] == 0
    assert actions["SENT"] + actions["DRAFTED"] == 216


def test_outputs_and_emails(result):
    res, _ = result
    assert res.workbook.exists()
    import openpyxl
    wb = openpyxl.load_workbook(res.workbook, read_only=True)
    assert {"Initial", "R1", "R2", "R3", "Escalation", "Responses", "Final_Actions", "Ignored", "Run_Summary"} <= set(wb.sheetnames)
    for name in ("stage_initial.csv", "stage_escalation.csv", "responses.csv", "final_actions.csv", "audit.jsonl"):
        assert (res.out_dir / name).exists(), name

    sent = message_from_bytes(Path(res.out_dir / "outbox/sent/INV-2026-10204_INITIAL.eml").read_bytes())
    assert sent["To"] == "ar@everesthardwarellc.example.com" and "INV-2026-10204" in sent["Subject"]
    body = sent.get_payload(decode=True).decode()
    assert "5,341.65" in body and "21 March 2026" in body

    draft = message_from_bytes(Path(res.out_dir / "outbox/drafts/INV-2026-10010_R1.eml").read_bytes())
    assert draft["X-Unsent"] == "1" and "PAYMENT_PROMISED" in draft["X-Review-Note-2"]
    assert "30 March 2026" in draft.get_payload(decode=True).decode()


def test_rerun_is_idempotent(result):
    res, cfg = result
    again = run(cfg, analyzer=RuleBasedAnalyzer())
    recs = {r["document_number"]: r for r in again.records}
    assert recs["INV-2026-10204"]["final_action"] == "IGNORED"
    assert "already sent" in recs["INV-2026-10204"]["action_detail"]
    first = {r["document_number"]: r for r in res.records}
    sent_escalation = next(d for d, r in first.items() if r["stage"] == "ESCALATION" and r["final_action"] == "SENT")
    assert "cooldown" in recs[sent_escalation]["action_detail"]
    assert recs["INV-2026-10010"]["final_action"] == "DRAFTED"  # drafts are re-created, never auto-sent


class _Exploding(RuleBasedAnalyzer):
    def analyze(self, invoice, messages):
        if invoice.document_number == "INV-2026-10014":
            raise RuntimeError("model down")
        return super().analyze(invoice, messages)


def test_one_failure_does_not_stop_the_batch(tmp_path):
    cfg = Settings(input_path=DATASET, inbox_path=INBOX, output_dir=tmp_path / "o", state_dir=tmp_path / "s")
    res = run(cfg, analyzer=_Exploding())
    recs = {r["document_number"]: r for r in res.records}
    assert recs["INV-2026-10014"]["classification"] == "UNCLEAR"
    assert recs["INV-2026-10014"]["final_action"] == "DRAFTED"
    assert len(res.records) == 300


def test_progress_events_follow_the_pipeline(tmp_path):
    from collections_agent.pipeline import STEPS

    cfg = Settings(input_path=DATASET, inbox_path=INBOX, output_dir=tmp_path / "out", state_dir=tmp_path / "state")
    events = []
    res = run(cfg, analyzer=RuleBasedAnalyzer(), progress=events.append)
    order = list(dict.fromkeys(e["step"] for e in events))
    assert order == list(STEPS)
    assert all(0 <= e["done"] <= e["total"] for e in events)
    last = events[-1]["counts"]
    assert last["rows"] == 300 and last["staged"] == sum(res.summary[f"stage_{s}"] for s in ("initial", "r1", "r2", "r3", "escalation"))
    assert last["sent"] == res.summary["action_sent"] and last["drafted"] == res.summary["action_drafted"]
    assert last["replies"] == res.summary["responses_matched"] == last["analysed"]


def test_progress_callback_errors_do_not_break_the_run(tmp_path):
    cfg = Settings(input_path=DATASET, inbox_path=INBOX, output_dir=tmp_path / "out", state_dir=tmp_path / "state")

    def boom(_):
        raise RuntimeError("listener bug")
    assert len(run(cfg, analyzer=RuleBasedAnalyzer(), progress=boom).records) == 300
