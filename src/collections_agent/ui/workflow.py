"""The live workflow diagram shown while a run is in progress (and, finished, on the Summary sheet).

Only static labels and integers go into the HTML: every number from the API is passed through int(), so no
untrusted text reaches unsafe_allow_html. The styles (and the animations) live in excel.css.
"""
from __future__ import annotations

from html import escape

# (key, title, what happens) in pipeline order; keys match collections_agent.pipeline.STEPS
STEPS = [
    ("ingest", "Ingest", "Read the AR workbook"),
    ("stage", "Stage", "Split by days overdue"),
    ("match", "Match replies", "Score inbox messages"),
    ("analyse", "Analyse", "Classify each reply"),
    ("decide", "Decide & act", "Review policy, send or draft"),
    ("report", "Report", "results.xlsx, CSVs, audit"),
]
KEYS = [k for k, _, _ in STEPS]
COUNTERS = [("rows", "Rows"), ("staged", "Staged"), ("replies", "Replies"), ("analysed", "Analysed"),
            ("review", "Need review"), ("sent", "Sent"), ("drafted", "Drafted"), ("ignored", "Ignored")]


def _int(value) -> int:
    try:
        return max(0, int(value))
    except (TypeError, ValueError):
        return 0


def step_index(progress: dict | None) -> int:
    """Index of the active step; -1 before the first progress event (queued)."""
    step = (progress or {}).get("step")
    return KEYS.index(step) if step in KEYS else -1


def final_progress(summary: dict) -> dict:
    """The progress a finished run ended on, rebuilt from its summary (for replay and the Summary sheet)."""
    s = summary or {}
    rows = _int(s.get("input_rows"))
    staged = sum(_int(s.get(f"stage_{k}")) for k in ("initial", "r1", "r2", "r3", "escalation"))
    counts = {"rows": rows, "staged": staged, "replies": _int(s.get("responses_matched")),
              "analysed": _int(s.get("responses_matched")), "review": _int(s.get("human_review_needed")),
              **{k: _int(s.get(f"action_{k}")) for k in ("sent", "drafted", "ignored", "failed")}}
    return {"step": "report", "done": 1, "total": 1, "counts": counts}


def replay_frames(summary: dict, seen: set[str]) -> list[dict]:
    """One frame per step the live view never showed, so a fast run still visibly walks the pipeline."""
    final = final_progress(summary)
    c = final["counts"]
    totals = {"ingest": 1, "stage": 1, "match": c["staged"], "analyse": c["analysed"], "decide": c["rows"], "report": 1}
    return [{"step": k, "done": totals[k], "total": totals[k], "counts": c} for k in KEYS if k not in seen]


def workflow_html(progress: dict | None, *, state: str = "running", elapsed_s: float | None = None) -> str:
    """state: running | done | failed."""
    active = len(KEYS) if state == "done" else step_index(progress)
    done_n, total = _int((progress or {}).get("done")), _int((progress or {}).get("total"))
    pct = 100 if state == "done" else (round(100 * done_n / total) if total else 0)
    counts = (progress or {}).get("counts") or {}

    parts = []
    for i, (key, title, what) in enumerate(STEPS):
        if i < active:
            cls, badge = "done", "✓"
        elif i == active:
            cls, badge = ("failed", "✕") if state == "failed" else ("active", str(i + 1))
        else:
            cls, badge = "todo", str(i + 1)
        if i:  # the connector into this node: solid once passed, flowing into the active step
            link = "done" if i < active else ("flow" if i == active and state == "running" else "")
            parts.append(f'<div class="xl-flow-link {link}"><span></span></div>')
        meter = ""
        if cls == "active":
            count = f"{done_n:,} / {total:,}" if total > 1 else "working…"
            meter = (f'<div class="xl-flow-meter"><div style="width:{pct}%"></div></div>'
                     f'<div class="xl-flow-count">{count}</div>')
        parts.append(f'<div class="xl-flow-node {cls}"><div class="xl-flow-badge">{badge}</div>'
                     f'<div class="xl-flow-title">{escape(title)}</div><div class="xl-flow-what">{escape(what)}</div>'
                     f'{meter}</div>')

    chips = "".join(f'<div class="xl-flow-chip{" on" if _int(counts.get(k)) else ""}"><b>{_int(counts.get(k)):,}</b>'
                    f'<span>{escape(label)}</span></div>' for k, label in COUNTERS)
    if state == "done":
        head = "Run complete"
    elif state == "failed":
        head = "Run failed"
    elif active < 0:
        head = "Queued: waiting for the engine…"
    else:
        head = f"Step {active + 1} of {len(STEPS)}: {escape(STEPS[active][1])}"
    if elapsed_s is not None:
        head += f" · {int(elapsed_s)} s"
    return (f'<div class="xl-flow xl-flow-{state}"><div class="xl-flow-head">{head}</div>'
            f'<div class="xl-flow-track">{"".join(parts)}</div><div class="xl-flow-chips">{chips}</div></div>')
