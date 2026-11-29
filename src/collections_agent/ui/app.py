"""Collections Agent: an Excel-style Streamlit front-end over the Collections API.

Run with `uv run collections-ui` (the API must be running: `uv run collections-api`). Business logic lives in
the API; this file only shows what the API returns. Untrusted text (customer email, model output, error text) goes
through st.text / st.caption / st.error / AG Grid text cells, never through unsafe_allow_html.
"""
from __future__ import annotations

import time
from contextlib import contextmanager

import pandas as pd
import streamlit as st

from collections_agent.ui.client import ApiError, CollectionsClient
from collections_agent.ui.grid import load_css, render_grid
from collections_agent.ui.workflow import KEYS as FLOW_STEPS, final_progress, replay_frames, workflow_html
from collections_agent.ui.sheets import (
    FINAL_SHEET, REVIEW_SHEET, STAGE_SHEETS, SUMMARY_LABELS, amount_stats, awaiting_count, changed_decisions,
    fill_awaiting, final_table, read_ar_preview, review_table, stage_table, upload_fingerprint,
)

SUMMARY = "Summary"
AR_DATA = "AR_Data"
EXPORTS = ["results.xlsx", "final_actions.csv", "responses.csv", "audit.jsonl"]
ANALYZERS = ["auto", "llm", "agent", "rules"]
REPLAY_STEP_S = 0.25  # a fast run still walks the diagram, one step at a time

st.set_page_config(page_title="Collections Agent", page_icon="📗", layout="wide", initial_sidebar_state="collapsed")
st.markdown(f"<style>{load_css()}</style>", unsafe_allow_html=True)  # static file, no data in it

ss = st.session_state
ss.setdefault("client", CollectionsClient())
ss.setdefault("review_version", 0)
client: CollectionsClient = ss.client


# ---------------------------------------------------------------- state helpers

def _banner(kind: str, text: str) -> None:
    ss.banner = (kind, text)


def _records() -> list[dict]:
    run = ss.get("run_state") or {}
    return run.get("records") or [] if run.get("status") == "done" else []


def _load_run(state: dict) -> None:
    ss.run_state = state
    ss.run_id = state["run_id"]
    st.query_params["run"] = state["run_id"]
    review = review_table(_records())
    ss.review_original = review
    ss.review_working = review.copy()
    ss.review_version += 1
    ss.files = None
    ss.drafts = {}
    ss.recent_runs = None  # refetch File ▸ Open recent


def _reset() -> None:
    keep = {"client": ss.client, "review_version": ss.review_version + 1}
    for k in list(ss.keys()):
        del ss[k]
    ss.update(keep)
    st.query_params.clear()


def _flow(slot, progress: dict | None, state: str, t0: float) -> None:
    slot.markdown(workflow_html(progress, state=state, elapsed_s=time.monotonic() - t0), unsafe_allow_html=True)


def _wait(run_id: str) -> dict:
    """Poll the run and animate the workflow diagram from its live progress."""
    t0 = time.monotonic()
    slot = st.empty()
    seen: set[str] = set()
    last: dict = {}

    def tick(s: dict) -> None:
        progress = s.get("progress")
        if s.get("status") == "running":
            if progress and progress.get("step") in FLOW_STEPS:
                # steps between two polls happened too: mark them seen, they show as done
                seen.update(FLOW_STEPS[:FLOW_STEPS.index(progress["step"]) + 1])
                last.update(progress)
            _flow(slot, progress, "running", t0)

    _flow(slot, None, "running", t0)
    state = client.wait_for_run(run_id, on_tick=tick, interval_s=0.5)
    if state.get("status") == "done":
        for frame in replay_frames(state.get("summary") or {}, seen):
            _flow(slot, frame, "running", t0)
            time.sleep(REPLAY_STEP_S)
        _flow(slot, final_progress(state.get("summary") or {}), "done", t0)
    else:
        _flow(slot, last or None, "failed", t0)
    return state


def _health() -> tuple[dict | None, str | None]:
    try:
        return client.health(), None
    except ApiError as e:
        return None, e.message


health, down_message = _health()
api_down = health is None


# ---------------------------------------------------------------- actions

def _do_run() -> None:
    ss.banner = None
    upload = ss.get("upload")
    if not upload:
        return _banner("error", "Upload the AR workbook first.")
    try:
        started = client.start_run(upload["bytes"], upload["name"], ss.get("analyzer", "auto"), ss.get("as_of"))
    except ApiError as e:
        return _banner("error", e.message)
    # Remember the run before waiting: a click during the wait stops this script, and the next rerun resumes it.
    ss.pending_run = started["run_id"]
    st.query_params["run"] = started["run_id"]
    st.rerun()  # redraw with the ribbon disabled, then wait




def _resume_pending() -> None:
    run_id = ss.pending_run
    try:
        done = _wait(run_id)
    except ApiError as e:
        return _banner("error", f"{e.message}. Run {run_id} is still pending; it will be picked up again.")
    ss.pending_run = None
    ss.recent_runs = None
    if done.get("status") != "done":
        return _banner("error", done.get("error") or "The run failed")
    _load_run(done)
    drafted = int((done.get("summary") or {}).get("action_drafted") or 0)
    ss.sheet = REVIEW_SHEET if drafted else SUMMARY
    _banner("success", f"Run {done['run_id']} finished.")


def _open(run_id: str) -> None:
    ss.banner = None
    try:
        state = client.get_run(run_id)
    except ApiError as e:
        return _banner("error", f"Run not found: {run_id}" if e.status == 404 else e.message)
    if state.get("status") == "running":
        ss.pending_run = run_id
        st.query_params["run"] = run_id
        st.rerun()
    if state.get("status") != "done":
        ss.run_state, ss.run_id = None, None
        return _banner("error", state.get("error") or f"Run {run_id} failed")
    _load_run(state)
    ss.sheet = SUMMARY


@st.dialog("Release decisions")
def _confirm_release(decisions: dict[str, str]) -> None:
    approve = sum(1 for v in decisions.values() if v == "APPROVE")
    st.markdown(f"Release {approve}, hold {len(decisions) - approve}?")
    st.caption(f"Reviewer: {ss.get('reviewer', '').strip()} · TEST MODE: released emails are written as .eml files.")
    left, right = st.columns(2)
    if left.button("Confirm", key="confirm_release", type="primary", use_container_width=True):
        try:
            result = client.release(ss.run_id, ss.reviewer.strip(), decisions)
            _load_run(client.get_run(ss.run_id))
        except ApiError as e:
            _banner("error", e.message)
            st.rerun()
        sent = sum(1 for a in result["applied"] if a["final_action"] == "SENT")
        text = f"Released {sent}, held {len(result['applied']) - sent}."
        if result["errors"]:
            text += " Not applied: " + "; ".join(f"{e['document_number']} ({e['error']})" for e in result["errors"])
        _banner("warning" if result["errors"] else "success", text)
        ss.sheet = REVIEW_SHEET
        st.rerun()
    if right.button("Cancel", key="cancel_release", use_container_width=True):
        st.rerun()


def _do_release() -> None:
    ss.banner = None
    if not ss.get("run_id") or not _records():
        return _banner("error", "Run collections first.")
    if not str(ss.get("reviewer") or "").strip():
        return _banner("error", "Enter your name: releases are recorded against the reviewer.")
    decisions, invalid = changed_decisions(ss.review_original, ss.review_working)
    if invalid:
        return _banner("error", f"Fix these decisions (APPROVE or HOLD only): {', '.join(invalid)}")
    if not decisions:
        return _banner("error", f"Set APPROVE or HOLD in the Decision column of {REVIEW_SHEET} first.")
    _confirm_release(decisions)


def _fill(decision: str) -> None:
    if ss.get("review_working") is None:
        return
    ss.review_working = fill_awaiting(ss.review_working, decision)
    ss.review_version += 1
    ss.sheet = REVIEW_SHEET


# ---------------------------------------------------------------- first load: ?run=<id>

if not ss.get("run_state") and not ss.get("pending_run") and not ss.get("_param_checked") and not api_down:
    ss._param_checked = True  # only once the API answered, so a link opened while it was down loads later
    wanted = st.query_params.get("run")
    if wanted:
        try:
            state = client.get_run(wanted)
            if state.get("status") == "done":
                _load_run(state)
                ss.sheet = SUMMARY
            elif state.get("status") == "running":
                ss.pending_run = wanted
            else:
                _banner("error", state.get("error") or f"Run {wanted} failed")
        except ApiError as e:
            if e.status == 404:
                _banner("error", f"Run not found: {wanted}")
                del st.query_params["run"]
            else:
                _banner("error", e.message)


# ---------------------------------------------------------------- title bar

def _file_name() -> str:
    if ss.get("upload"):
        return ss.upload["name"]
    if ss.get("run_id"):
        return f"results_{ss.run_id}.xlsx"
    return "Book1"


with st.container(key="xl-title"):
    t1, t2, t3 = st.columns([2, 6, 2], vertical_alignment="center")
    t1.markdown("**▣ Collections Agent**")
    t2.text(_file_name())
    t3.markdown('<p style="text-align:right"><span class="xl-pill">TEST MODE</span></p>', unsafe_allow_html=True)


# ---------------------------------------------------------------- ribbon

@contextmanager
def _group(key: str, caption: str):
    """A ribbon group: its controls, then a small caption underneath, as in Excel."""
    with st.container(key=f"xl-group-{key}"):
        yield
        st.markdown(f'<div class="xl-group-caption">{caption}</div>', unsafe_allow_html=True)  # static captions only


def _recent_runs() -> list[dict]:
    """Cached in the session; refetched after a run, an open, a release or File ▸ Refresh."""
    if ss.get("recent_runs") is None and not api_down:
        try:
            ss.recent_runs = client.list_runs(20)
        except ApiError:
            return []
    return ss.get("recent_runs") or []


def _run_label(r: dict) -> str:
    return (f"{r['run_id']} · {r.get('as_of_date') or '-'} · {r.get('status')} · "
            f"sent {r.get('action_sent') if r.get('action_sent') is not None else '-'} / "
            f"drafts {r.get('action_drafted') if r.get('action_drafted') is not None else '-'}")


def _exports() -> dict[str, bytes]:
    if ss.get("files") is None and ss.get("run_id") and _records() and not api_down:
        files = {}
        for name in EXPORTS:
            try:
                files[name] = client.download(ss.run_id, name)
            except ApiError:
                pass
        ss.files = files
    return ss.get("files") or {}


busy = api_down or bool(ss.get("pending_run"))

with st.container(key="xl-ribbon"):
    file_tab, home_tab, review_tab = st.tabs(["File", "Home", "Review"])

    with file_tab:
        c1, c2, c3 = st.columns([5, 2, 4])
        with c1, _group("recent", "Open recent"):
            runs = _recent_runs()
            labels = {_run_label(r): r["run_id"] for r in runs}
            choice = st.selectbox("Recent runs", list(labels) or ["No runs yet"], key="recent",
                                  label_visibility="collapsed")
            o1, o2 = st.columns(2)
            if o1.button("Open", key="open_recent", disabled=busy or not labels, use_container_width=True):
                _open(labels[choice])
            if o2.button("Refresh", key="refresh_recent", disabled=api_down, use_container_width=True):
                ss.recent_runs = None
                st.rerun()
        with c2, _group("new", "New"):
            if st.button("New", key="new", help="Clear this session and start again"):
                _reset()
                st.rerun()
        with c3, _group("api", "Connection"):
            url = st.text_input("API URL", value=client.base_url, key="api_url")
            if st.button("Check connection", key="check_api"):
                ss.client = CollectionsClient(url.strip() or None)
                st.rerun()

    with home_tab:
        c1, c2, c3 = st.columns([3, 5, 4])
        with c1, _group("workbook", "Workbook"):
            up = st.file_uploader("AR workbook (.xlsx)", type=["xlsx"], key="uploader", label_visibility="collapsed")
            if up is not None:
                data = up.getvalue()
                fp = upload_fingerprint(up.name, data)
                if (ss.get("upload") or {}).get("fingerprint") != fp:
                    ss.upload = {"name": up.name, "bytes": data, "fingerprint": fp}
                    ss.pop("ar_preview", None)
                    ss.sheet = AR_DATA
                ss._had_upload = True
            elif ss.pop("_had_upload", False):  # the user removed the file from the uploader
                ss.pop("upload", None)
                ss.pop("ar_preview", None)
        with c2, _group("run", "Run"):
            a, b, c = st.columns([2, 2, 3], vertical_alignment="bottom")
            a.selectbox("Analyzer", ANALYZERS, key="analyzer")
            b.date_input("As of", value=None, key="as_of", help="Leave blank to use Controls!B2")
            if c.button("▶ Run Collections", key="run", type="primary", disabled=busy or not ss.get("upload"),
                        use_container_width=True):
                _do_run()
        with c3, _group("export", "Export"):
            files = _exports()
            e1, e2 = st.columns(2)
            for i, name in enumerate(EXPORTS):
                (e1 if i % 2 == 0 else e2).download_button(
                    name, data=files.get(name, b""), file_name=name, key=f"dl_{name}",
                    disabled=name not in files, use_container_width=True, on_click="ignore")

    with review_tab:
        c1, c2, c3 = st.columns([3, 4, 3])
        with c1, _group("reviewer", "Reviewer"):
            st.text_input("Reviewer name", key="reviewer", placeholder="Your name")
        with c2, _group("fill", "Set awaiting rows"):
            f1, f2 = st.columns(2)
            if f1.button("Set awaiting → APPROVE", key="fill_approve", use_container_width=True):
                _fill("APPROVE")
            if f2.button("Set awaiting → HOLD", key="fill_hold", use_container_width=True):
                _fill("HOLD")
        with c3, _group("release", "Release"):
            if st.button("Release decisions", key="release", type="primary", use_container_width=True,
                         disabled=busy or not ss.get("run_id")):
                _do_release()


# ---------------------------------------------------------------- a run in progress (started here or resumed)

if ss.get("pending_run") and not api_down:
    _resume_pending()


# ---------------------------------------------------------------- banners

if api_down:
    st.error(f"{down_message}. Start it with: uv run collections-api")
if ss.get("banner"):
    kind, text = ss.banner
    {"error": st.error, "success": st.success, "warning": st.warning}.get(kind, st.info)(text)


# ---------------------------------------------------------------- formula bar (filled after the grid renders)

fx_slot = st.container(key="xl-fx")


# ---------------------------------------------------------------- sheet area

records = _records()
options = [SUMMARY] + ([AR_DATA] if ss.get("upload") else []) + (
    [s for _, s in STAGE_SHEETS] + [FINAL_SHEET, REVIEW_SHEET] if records else [])
if ss.get("sheet") not in options:
    ss.sheet = AR_DATA if AR_DATA in options and not records else SUMMARY
active = ss.sheet
view_rows: list[dict] = []
selected: list[dict] = []
version = ss.review_version


def _summary() -> None:
    summary = (ss.get("run_state") or {}).get("summary") if records else None
    if not summary:
        st.info("Upload the AR workbook on the Home tab, then click ▶ Run Collections. "
                "Runs started from Excel can be opened from File ▸ Open recent.")
        return
    for start in range(0, len(SUMMARY_LABELS), 4):
        cols = st.columns(4)
        for col, (key, label) in zip(cols, SUMMARY_LABELS[start:start + 4]):
            col.metric(label, str(summary.get(key, "-")))
    stages = pd.DataFrame({"Stage": ["Initial", "R1", "R2", "R3", "Escalation"],
                           "Invoices": [int(summary.get(f"stage_{k}") or 0) for k in ("initial", "r1", "r2", "r3", "escalation")]})
    st.bar_chart(stages, x="Stage", y="Invoices", color="#217346", height=220, sort=False)
    st.markdown(workflow_html(final_progress(summary), state="done"), unsafe_allow_html=True)


def _draft_preview(row: dict | None) -> None:
    if not row:
        st.caption("Select a row to read its draft email.")
        return
    doc = str(row.get("Document Number") or "")
    drafts = ss.setdefault("drafts", {})
    if doc not in drafts:
        try:
            drafts[doc] = client.get_draft(ss.run_id, doc)
        except ApiError as e:
            drafts[doc] = {"error": "No draft for this row." if e.status == 404 else e.message}
    draft = drafts[doc]
    if "error" in draft:
        st.caption(draft["error"])
        return
    st.text(f"To: {draft.get('to', '')}")
    st.text(f"Subject: {draft.get('subject', '')}")
    st.text_area("Body", draft.get("body", ""), height=300, disabled=True, key=f"draft_body_{doc}")
    for note in draft.get("review_notes") or []:
        st.caption(note)


if active == SUMMARY:
    _summary()
elif active == AR_DATA:
    upload = ss.upload
    preview = ss.get("ar_preview")
    if preview is None:
        try:
            preview = read_ar_preview(upload["bytes"])
        except ValueError as e:
            preview = (None, str(e))
        ss.ar_preview = preview
    name, df = preview
    if name is None:
        st.error(str(df).capitalize())
    else:
        st.caption(f"Preview (as uploaded) · sheet {name} · {len(df)} rows")
        view = render_grid(df, key=f"grid-ar-{upload['name']}-{len(upload['bytes'])}")
        view_rows, selected = view.data.to_dict("records"), view.selected
elif active == REVIEW_SHEET:
    left, right = st.columns([3, 2])
    with left:
        view = render_grid(ss.review_working, key=f"grid-review-{ss.run_id}-{version}", editable_decision=True)
        ss.review_working = view.data
        view_rows, selected = view.data.to_dict("records"), view.selected
    with right:
        st.markdown("**Draft email**")
        _draft_preview(selected[0] if selected else None)
else:
    stage = next((code for code, sheet in STAGE_SHEETS if sheet == active), None)
    df = stage_table(records, stage) if stage else final_table(records)
    view = render_grid(df, key=f"grid-{active}-{ss.run_id}-{version}")
    view_rows, selected = view.data.to_dict("records"), view.selected

with fx_slot:
    n1, n2, n3 = st.columns([1.4, 0.3, 10], gap="small")
    row = selected[0] if selected else None
    texts = [str(v) for k, v in (row or {}).items() if isinstance(v, str) and not k.startswith("_")]
    n1.text(str((row or {}).get("Document Number") or (row or {}).get("Source Row") or "A1"))
    n2.text("fx")
    n3.text(max(texts, key=len) if texts else "")


# ---------------------------------------------------------------- sheet tabs (bottom)

def _tab_label(option: str) -> str:
    return f"{REVIEW_SHEET} ({awaiting_count(records)})" if option == REVIEW_SHEET else option


with st.container(key="xl-sheets"):
    st.segmented_control("Sheets", options, key="sheet", format_func=_tab_label, label_visibility="collapsed")


# ---------------------------------------------------------------- status bar

with st.container(key="xl-status"):
    s1, s2 = st.columns([3, 2])
    total, count = amount_stats(selected or view_rows)
    state = "API not reachable" if api_down else ("Running…" if ss.get("pending_run") else "Ready")
    mode = "" if api_down else (" · LLM configured" if health.get("llm_configured") else " · Rules only")
    run_part = f" · Run {ss.run_id}" if ss.get("run_id") else ""
    s1.caption(f"{state}{run_part} · {len(view_rows)} rows{mode}")
    s2.caption(f"Sum: {total:,.2f}    Count: {count}" if count else "")
