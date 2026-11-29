"""Orchestration: preprocess -> stage -> match replies -> analyse -> decide -> send/draft -> report.

Each invoice is processed in its own try/except, so one failure is recorded as FAILED and the batch goes on.
"""
from __future__ import annotations

import json
import logging
import os
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable

from .analysis import Analyzer, LLMAnalyzer, RuleBasedAnalyzer, unclear
from .audit import AuditLog
from .composer import compose
from .config import Settings
from .eligibility import split_by_stage
from .ingest import load_ar
from .mailbox import MailboxProvider, MockMailbox
from .matching import match_replies
from .models import Action, EmailMessage, Invoice, MatchResult, ResponseAnalysis
from .policy import decide
from .report import write_outputs
from .sender import SendLog, TestModeSender

log = logging.getLogger(__name__)


def save_run(out_dir: Path, records: list[dict], summary: dict) -> None:
    """Machine-readable run state, so review decisions can be applied later (CLI, API or Excel add-in)."""
    payload = {"summary": summary, "records": records}
    (out_dir / "run.json").write_text(json.dumps(payload, default=str, indent=1), encoding="utf-8")


def load_run(out_dir: Path) -> dict:
    return json.loads((Path(out_dir) / "run.json").read_text(encoding="utf-8"))


@dataclass
class RunResult:
    run_id: str
    out_dir: Path
    workbook: Path
    records: list[dict]
    summary: dict


def make_analyzer(cfg: Settings, messages: list[EmailMessage], invoices: list[Invoice], as_of) -> Analyzer:
    choice = cfg.analyzer
    if choice == "auto":
        choice = "llm" if os.getenv("OPENAI_API_KEY") else "rules"
        if choice == "rules":
            log.warning("OPENAI_API_KEY not set: using the offline rule-based analyzer")
    if choice == "rules":
        return RuleBasedAnalyzer()
    if choice == "llm":
        return LLMAnalyzer(cfg.model, timeout_s=cfg.llm_timeout_s)
    if choice == "agent":
        from .agent import AgentAnalyzer

        return AgentAnalyzer(messages, invoices, as_of, model=cfg.model, threshold=cfg.match_threshold,
                             timeout_s=cfg.llm_timeout_s)
    raise ValueError(f"unknown analyzer {cfg.analyzer!r}")


def _base_record(row) -> dict:
    inv = row.invoice
    return {
        "source_row": row.source_row,
        "document_number": row.document_number,
        "customer_name": row.customer_name,
        "customer_email": row.customer_email,
        "amount": row.amount,
        "due_date": row.due_date,
        "aging_days": inv.aging_days if inv else row.aging_days,
        "stage": inv.stage.value if inv and inv.stage else None,
        "stage_label": inv.stage.label if inv and inv.stage else None,
    }


ProgressFn = Callable[[dict], None]
STEPS = ("ingest", "stage", "match", "analyse", "decide", "report")


def run(cfg: Settings, *, analyzer: Analyzer | None = None, mailbox: MailboxProvider | None = None,
        sender=None, fresh: bool = False, run_id: str | None = None, progress: ProgressFn | None = None) -> RunResult:
    """`progress`, when given, receives {"step", "done", "total", "counts"} as the run moves through STEPS."""
    counts: dict[str, int] = {}

    def emit(step: str, done: int, total: int, **more: int) -> None:
        if progress is None:
            return
        counts.update(more)
        try:
            progress({"step": step, "done": done, "total": total, "counts": dict(counts)})
        except Exception:  # noqa: BLE001 - a progress listener must never break the run
            log.debug("progress callback failed", exc_info=True)

    emit("ingest", 0, 1)
    ingest = load_ar(cfg.input_path, cfg.as_of)
    as_of = ingest.as_of
    emit("ingest", 1, 1, rows=len(ingest.rows))
    run_id = run_id or f"{as_of:%Y%m%d}-{datetime.now():%H%M%S}"
    out_dir = Path(cfg.output_dir) / run_id
    audit = AuditLog(out_dir / "audit.jsonl", run_id)
    audit.event("run_start", input=str(cfg.input_path), as_of=as_of, test_mode=cfg.test_mode, rows=len(ingest.rows))
    for w in ingest.warnings:
        audit.event("data_warning", message=w)

    mailbox = mailbox or MockMailbox(cfg.inbox_path)
    messages = mailbox.list_messages()
    staged = [i for i in ingest.invoices if i.stage is not None]
    analyzer = analyzer or make_analyzer(cfg, messages, ingest.invoices, as_of)
    sender = sender or TestModeSender(out_dir / "outbox", cfg)
    send_log = SendLog(Path(cfg.state_dir) / "send_log.json", cfg.escalation_cooldown_days)
    if fresh:
        send_log.data = {}
    stage_counts = Counter(i.stage.value for i in staged)
    emit("stage", 1, 1, staged=len(staged), **{f"stage_{s.lower()}": n for s, n in stage_counts.items()})

    # 1) deterministic matching for every staged invoice
    matches: dict[str, MatchResult] = {}
    emit("match", 0, len(staged), replies=0)
    for n, inv in enumerate(staged, 1):
        try:
            matches[inv.document_number] = match_replies(inv, messages, as_of, cfg.match_threshold)
        except Exception as exc:  # noqa: BLE001
            matches[inv.document_number] = MatchResult()
            audit.event("error", step="match", document_number=inv.document_number, error=repr(exc))
        emit("match", n, len(staged), replies=sum(1 for m in matches.values() if m.messages))

    # 2) analysis only where something matched (no LLM call for invoices without replies)
    to_analyse = [i for i in staged if matches[i.document_number].messages]

    def analyse(inv: Invoice) -> tuple[str, ResponseAnalysis]:
        try:
            return inv.document_number, analyzer.analyze(inv, matches[inv.document_number].messages)
        except Exception as exc:  # noqa: BLE001 - fail safe to review
            return inv.document_number, unclear(f"{type(exc).__name__}")

    workers = cfg.llm_max_concurrency if getattr(analyzer, "name", "") in ("llm", "agent") else 1
    analyses: dict[str, ResponseAnalysis] = {}
    emit("analyse", 0, len(to_analyse), analysed=0)
    if to_analyse:  # first call alone: a bad key or model name trips the breaker after one request, not one per worker
        doc, first = analyse(to_analyse[0])
        analyses[doc] = first
        emit("analyse", 1, len(to_analyse), analysed=1)
    with ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
        for doc, a in pool.map(analyse, to_analyse[1:]):
            analyses[doc] = a
            emit("analyse", len(analyses), len(to_analyse), analysed=len(analyses))
    for doc, a in analyses.items():
        audit.event("analysis", document_number=doc, analyzer=getattr(analyzer, "name", "?"),
                    match_confidence=matches[doc].confidence, match_reasons=matches[doc].reasons, **a.model_dump())

    # 3) decide + act, per invoice, never stopping the batch
    records: list[dict] = []

    def emit_decide() -> None:
        acts = Counter(r.get("final_action") for r in records)
        emit("decide", len(records), len(ingest.rows), review=sum(1 for r in records if r.get("human_review_needed") == "Yes"),
             **{k.lower(): acts.get(k, 0) for k in ("SENT", "DRAFTED", "IGNORED", "FAILED")})

    emit_decide()
    for row in ingest.rows:
        rec = _base_record(row)
        inv = row.invoice
        if inv is None or inv.stage is None:
            rec.update(final_action=(row.action or Action.IGNORED).value, review_reason_codes=row.reason_code,
                       action_detail=row.reason, human_review_needed=None)
            audit.event("row", source_row=row.source_row, document_number=row.document_number,
                        action=rec["final_action"], reason_code=row.reason_code, reason=row.reason)
            records.append(rec)
            emit_decide()
            continue
        match = matches.get(inv.document_number, MatchResult())
        analysis = analyses.get(inv.document_number)
        rec.update(
            response_status={"none": "NO_RESPONSE", "high": "RESPONSE_FOUND", "low": "POSSIBLE_RESPONSE"}[match.confidence],
            match_confidence=match.confidence, messages_found=len(match.messages),
            analyzer=getattr(analyzer, "name", "?") if analysis else None,
        )
        if analysis:
            rec.update({k: v for k, v in analysis.model_dump().items() if k != "refers_to_other_invoices"})
            rec["response_summary"] = analysis.summary
        try:
            decision = decide(inv, match, analysis, cfg)
            rec.update(human_review_needed="Yes" if decision.human_review else "No",
                       review_reason_codes=", ".join(decision.reason_codes), review_reason=decision.reason)
            blocked = send_log.blocked(inv.document_number, inv.stage, as_of)
            if not inv.email_valid:
                rec.update(final_action=Action.FAILED.value, action_detail="No valid recipient address; fix contact data")
            elif blocked:
                rec.update(final_action=Action.IGNORED.value, action_detail=blocked)
            elif decision.human_review:
                notes = [f"Review reason: {decision.reason}"]
                if analysis:
                    notes.append(f"Reply ({analysis.classification}, {analysis.confidence:.2f}): {analysis.summary}")
                    notes.append(f"Evidence: {analysis.evidence_quote}")
                email = compose(inv, cfg, analysis, draft=True, reviewer_notes=notes)
                rec.update(final_action=Action.DRAFTED.value, artifact=sender.draft(email, as_of),
                           action_detail=f"Draft {inv.stage.label} awaiting human review")
            else:
                email = compose(inv, cfg, analysis, draft=False)
                rec.update(final_action=Action.SENT.value, artifact=sender.send(email, as_of),
                           action_detail=f"{inv.stage.label} sent" + (" (TEST_MODE: written to outbox)" if cfg.test_mode else ""))
                send_log.record(inv.document_number, inv.stage, as_of)
        except Exception as exc:  # noqa: BLE001
            log.exception("processing failed for %s", inv.document_number)
            rec.update(final_action=Action.FAILED.value, action_detail=f"Error: {type(exc).__name__}: {exc}")
            audit.event("error", step="act", document_number=inv.document_number, error=repr(exc))
        audit.event("decision", document_number=inv.document_number, stage=inv.stage.value,
                    human_review=rec.get("human_review_needed"), reason_codes=rec.get("review_reason_codes"),
                    action=rec.get("final_action"), detail=rec.get("action_detail"), artifact=rec.get("artifact"))
        records.append(rec)
        emit_decide()

    send_log.save()
    lists = split_by_stage(staged)
    actions = Counter(r["final_action"] for r in records)
    summary = {
        "run_id": run_id, "as_of_date": as_of, "test_mode": cfg.test_mode, "analyzer": getattr(analyzer, "name", "?"),
        "model": cfg.model if getattr(analyzer, "name", "") in ("llm", "agent") else "-",
        "input_rows": len(ingest.rows),
        **{f"stage_{s.value.lower()}": len(v) for s, v in lists.items()},
        "responses_matched": len(to_analyse),
        "human_review_needed": sum(1 for r in records if r.get("human_review_needed") == "Yes"),
        **{f"action_{k.lower()}": actions.get(k, 0) for k in ("SENT", "DRAFTED", "IGNORED", "FAILED")},
        "data_warnings": len(ingest.warnings),
    }
    assert len(records) == len(ingest.rows), "every input row must have exactly one final action"
    emit("report", 0, 1)
    workbook = write_outputs(records, summary, out_dir)
    save_run(out_dir, records, summary)
    emit("report", 1, 1)
    audit.event("run_end", **summary)
    audit.close()
    return RunResult(run_id=run_id, out_dir=out_dir, workbook=workbook, records=records, summary=summary)
