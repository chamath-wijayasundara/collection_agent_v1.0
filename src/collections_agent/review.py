"""Human-in-the-loop release step: a named reviewer approves or holds the drafts of a run.

Approve -> the draft is released as sent mail (review-only headers removed) and recorded in the send log.
Hold    -> the draft stays a draft, with the reviewer's decision recorded.
The analyzer and the policy never call this; only a person (CLI, API or Excel add-in) does.
"""
from __future__ import annotations

from datetime import date, datetime, timezone
from email import message_from_bytes, policy as email_policy
from pathlib import Path

from .audit import AuditLog
from .config import Settings
from .models import Action, Stage
from .pipeline import load_run, save_run
from .report import write_outputs
from .sender import SendLog

DECISIONS = {"APPROVE", "HOLD"}


def _release_eml(draft_path: Path, sent_dir: Path) -> Path:
    msg = message_from_bytes(draft_path.read_bytes(), policy=email_policy.default)
    for header in [h for h in msg.keys() if h.lower() == "x-unsent" or h.lower().startswith("x-review-note")]:
        del msg[header]
    sent_dir.mkdir(parents=True, exist_ok=True)
    target = sent_dir / draft_path.name
    target.write_bytes(bytes(msg))
    return target


def release(out_dir: Path | str, decisions: dict[str, str], reviewer: str, cfg: Settings) -> dict:
    reviewer = reviewer.strip()
    if not reviewer:
        raise ValueError("a reviewer name is required")
    if not cfg.test_mode:
        raise NotImplementedError("live release is not enabled in this prototype; run in TEST_MODE")
    out_dir = Path(out_dir)
    state = load_run(out_dir)
    records, summary = state["records"], state["summary"]
    as_of = date.fromisoformat(str(summary["as_of_date"]))
    send_log = SendLog(Path(cfg.state_dir) / "send_log.json", cfg.escalation_cooldown_days)
    audit = AuditLog(out_dir / "audit.jsonl", summary["run_id"])
    by_doc = {r["document_number"]: r for r in records}
    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    applied, errors = [], []

    for doc, raw_decision in decisions.items():
        decision = str(raw_decision).strip().upper()
        rec = by_doc.get(doc)
        if decision not in DECISIONS:
            errors.append({"document_number": doc, "error": f"unknown decision {raw_decision!r}"})
            continue
        if rec is None or rec.get("final_action") != Action.DRAFTED.value:
            errors.append({"document_number": doc, "error": "not a draft awaiting review"})
            continue
        try:
            if decision == "APPROVE":
                stage = Stage(rec["stage"])
                blocked = send_log.blocked(doc, stage, as_of)
                if blocked:
                    errors.append({"document_number": doc, "error": blocked})
                    continue
                sent = _release_eml(Path(rec["artifact"]), out_dir / "outbox" / "sent")
                rec.update(final_action=Action.SENT.value, artifact=str(sent),
                           action_detail=f"{rec['stage_label']} released by {reviewer} after review (TEST_MODE)")
                send_log.record(doc, stage, as_of)
            else:
                rec.update(action_detail=f"Held by {reviewer}; draft not sent")
            rec.update(review_decision=decision, reviewed_by=reviewer, reviewed_at=now)
            applied.append({"document_number": doc, "decision": decision, "final_action": rec["final_action"]})
            audit.event("review_decision", document_number=doc, decision=decision, reviewer=reviewer,
                        action=rec["final_action"], artifact=rec.get("artifact"))
        except Exception as exc:  # noqa: BLE001 - one bad draft must not block the others
            errors.append({"document_number": doc, "error": f"{type(exc).__name__}: {exc}"})
            audit.event("error", step="release", document_number=doc, error=repr(exc))

    send_log.save()
    actions = {k: sum(1 for r in records if r.get("final_action") == k) for k in ("SENT", "DRAFTED", "IGNORED", "FAILED")}
    summary.update({f"action_{k.lower()}": v for k, v in actions.items()})
    write_outputs(records, summary, out_dir)
    save_run(out_dir, records, summary)
    audit.close()
    return {"applied": applied, "errors": errors, "summary": summary}
