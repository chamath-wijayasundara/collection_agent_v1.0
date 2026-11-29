from pathlib import Path

import pytest

pytest.importorskip("streamlit")
pytest.importorskip("st_aggrid")

from streamlit.testing.v1 import AppTest  # noqa: E402

from collections_agent.ui.client import ApiError  # noqa: E402

from .conftest import DATASET  # noqa: E402

APP = str(Path(__file__).resolve().parents[1] / "src" / "collections_agent" / "ui" / "app.py")

SUMMARY = {"run_id": "r1", "as_of_date": "2026-03-25", "analyzer": "rules", "stage_initial": 0, "stage_r1": 1,
           "stage_r2": 1, "stage_r3": 1, "stage_escalation": 0, "responses_matched": 2, "action_sent": 1,
           "action_drafted": 2, "action_ignored": 0, "action_failed": 0}


def _rec(doc, stage, final, **kw):
    return {"source_row": 2, "document_number": doc, "customer_name": "Acme", "customer_email": "a@acme.example",
            "amount": 1000.0, "due_date": "2026-03-01", "aging_days": 6, "stage": stage, "stage_label": stage,
            "final_action": final, **kw}


RUN = {"run_id": "r1", "status": "done", "summary": SUMMARY, "records": [
    _rec("INV-1", "R1", "DRAFTED", classification="DISPUTE", response_summary="<b>price</b> wrong"),
    _rec("INV-2", "R2", "DRAFTED"),
    _rec("INV-3", "R3", "SENT"),
]}


class FakeClient:
    base_url = "http://fake"

    def __init__(self):
        self.calls = []
        self.down = None
        self.runs = {"r1": RUN}

    def _log(self, name, *args):
        self.calls.append((name, *args))
        if self.down and name != "health":
            raise self.down

    def health(self):
        self.calls.append(("health",))
        if self.down:
            raise self.down
        return {"status": "ok", "test_mode": True, "llm_configured": False}

    def start_run(self, workbook, filename, analyzer, as_of=None):
        self._log("start_run", filename, analyzer, as_of)
        return {"run_id": "r1", "status": "running"}

    def get_run(self, run_id):
        self._log("get_run", run_id)
        if run_id not in self.runs:
            raise ApiError(404, "run not found")
        return self.runs[run_id]

    def wait_for_run(self, run_id, on_tick=None, **kw):
        state = self.get_run(run_id)
        if on_tick:
            on_tick(state)
        return state

    def get_draft(self, run_id, doc):
        self._log("get_draft", run_id, doc)
        return {"document_number": doc, "to": "a@acme.example", "subject": f"Reminder {doc}", "body": "Hello",
                "review_notes": ["note"]}

    def release(self, run_id, reviewer, decisions):
        self._log("release", run_id, reviewer, decisions)
        return {"applied": [], "errors": [], "summary": SUMMARY}

    def list_runs(self, limit=20):
        self._log("list_runs", limit)
        return [{"run_id": "r1", "status": "done", "as_of_date": "2026-03-25", "analyzer": "rules",
                 "started_at": "2026-11-29T10:00:00+00:00", "action_sent": 1, "action_drafted": 2, "action_failed": 0}]

    def download(self, run_id, name):
        self._log("download", run_id, name)
        return b"data"


@pytest.fixture()
def fake():
    return FakeClient()


def _app(fake):
    at = AppTest.from_file(APP, default_timeout=20)
    at.session_state["client"] = fake
    return at


def _texts(at, kind):
    return [e.value for e in getattr(at, kind)]


def _loaded(fake):
    at = _app(fake)
    at.query_params["run"] = "r1"
    at.run()
    assert at.session_state["run_id"] == "r1"
    return at


def test_renders_empty(fake):
    at = _app(fake)
    at.run()
    assert not at.exception
    assert "TEST MODE" in "".join(_texts(at, "markdown"))


def test_run_flow(fake):
    at = _app(fake)
    at.session_state["upload"] = {"name": "ar.xlsx", "bytes": DATASET.read_bytes()}
    at.run()
    at.button(key="run").click().run()
    assert not at.exception
    assert [c[0] for c in fake.calls if c[0] == "start_run"] == ["start_run"]
    assert at.session_state["run_id"] == "r1"
    assert at.query_params["run"] in ("r1", ["r1"])
    assert at.session_state["sheet"].startswith("CA Review")


def test_failed_run_shows_error(fake):
    fake.runs["r1"] = {"run_id": "r1", "status": "failed", "error": "ValueError: no AR_Data sheet"}
    at = _app(fake)
    at.session_state["upload"] = {"name": "ar.xlsx", "bytes": DATASET.read_bytes()}
    at.run()
    at.button(key="run").click().run()
    assert any("no AR_Data sheet" in t for t in _texts(at, "error"))


def test_api_down_keeps_last_run(fake):
    at = _loaded(fake)
    fake.down = ApiError(0, "Cannot reach the Collections API (refused)")
    at.run()
    assert not at.exception
    assert any("Start it with: uv run collections-api" in t for t in _texts(at, "error"))
    assert at.button(key="run").disabled and at.button(key="release").disabled
    assert at.session_state["run_state"]["run_id"] == "r1"


def test_unknown_run_param(fake):
    at = _app(fake)
    at.query_params["run"] = "nope-123456"
    at.run()
    assert not at.exception
    assert "Run not found: nope-123456" in _texts(at, "error")
    assert "run" not in at.query_params


def test_release_guards(fake):
    at = _loaded(fake)
    at.button(key="release").click().run()
    assert "Enter your name: releases are recorded against the reviewer." in _texts(at, "error")
    at.text_input(key="reviewer").input("Ann").run()
    at.button(key="release").click().run()
    assert "Set APPROVE or HOLD in the Decision column of CA Review first." in _texts(at, "error")
    assert not [c for c in fake.calls if c[0] == "release"]


def test_fill_then_release_opens_confirm(fake):
    at = _loaded(fake)
    at.text_input(key="reviewer").input("Ann").run()
    at.button(key="fill_approve").click().run()
    at.button(key="release").click().run()
    assert not at.exception
    assert any("Release 2, hold 0?" in t for t in _texts(at, "markdown"))


def test_open_recent_lists_runs(fake):
    at = _app(fake)
    at.run()
    options = at.selectbox(key="recent").options
    assert any(o.startswith("r1 · 2026-03-25 · done") for o in options)
    at.button(key="open_recent").click().run()
    assert at.session_state["run_id"] == "r1"


def test_untrusted_text_not_in_html(fake):
    at = _loaded(fake)
    assert not any("<b>price</b>" in t for t in _texts(at, "markdown"))


class Interrupted(FakeClient):
    def wait_for_run(self, run_id, on_tick=None, **kw):
        raise ApiError(0, "Request timed out after 30 s")


def test_run_id_kept_when_wait_interrupted():
    fake = Interrupted()
    at = _app(fake)
    at.session_state["upload"] = {"name": "ar.xlsx", "bytes": b"PK.."}
    at.run()
    at.button(key="run").click().run()
    assert at.session_state["pending_run"] == "r1"
    assert at.query_params["run"] in ("r1", ["r1"])
    assert at.button(key="run").disabled


def test_pending_run_resumes(fake):
    at = _app(fake)
    at.session_state["pending_run"] = "r1"
    at.run()
    assert not at.exception
    assert at.session_state["run_id"] == "r1" and not at.session_state["pending_run"]


def test_run_param_loads_after_api_recovers(fake):
    at = _app(fake)
    at.query_params["run"] = "r1"
    fake.down = ApiError(0, "Cannot reach the Collections API (refused)")
    at.run()
    fake.down = None
    at.run()
    assert at.session_state["run_id"] == "r1"


def test_recent_runs_not_refetched_every_rerun(fake):
    at = _app(fake)
    at.run()
    at.run()
    at.run()
    assert len([c for c in fake.calls if c[0] == "list_runs"]) == 1


def test_run_shows_live_workflow(fake):
    progress = {"run_id": "r1", "status": "running",
                "progress": {"step": "analyse", "done": 3, "total": 10, "counts": {"rows": 300, "replies": 10}}}
    ticks = []

    def wait_for_run(run_id, on_tick=None, **kw):
        on_tick(progress)
        ticks.append(kw.get("interval_s"))
        return fake.get_run(run_id)
    fake.wait_for_run = wait_for_run
    at = _app(fake)
    at.session_state["upload"] = {"name": "ar.xlsx", "bytes": DATASET.read_bytes()}
    at.run()
    at.button(key="run").click().run()
    assert not at.exception
    html = "".join(_texts(at, "markdown"))
    assert "Run complete" in html and "xl-flow-node done" in html
    assert ticks == [0.5]
