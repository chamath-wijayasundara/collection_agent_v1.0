from collections_agent.pipeline import STEPS
from collections_agent.ui.workflow import KEYS, final_progress, replay_frames, step_index, workflow_html

SUMMARY = {"input_rows": 300, "stage_initial": 1, "stage_r1": 2, "stage_r2": 5, "stage_r3": 6, "stage_escalation": 202,
           "responses_matched": 30, "human_review_needed": 29, "action_sent": 187, "action_drafted": 29,
           "action_ignored": 84, "action_failed": 0}


def test_steps_match_the_pipeline():
    assert KEYS == list(STEPS)


def test_queued_then_active_step():
    assert step_index(None) == -1 and "Queued" in workflow_html(None)
    html = workflow_html({"step": "match", "done": 54, "total": 216, "counts": {"rows": 300, "staged": 216}})
    assert "Step 3 of 6: Match replies" in html
    assert html.count('xl-flow-node done') == 2 and html.count('xl-flow-node active') == 1
    assert "54 / 216" in html and "width:25%" in html
    assert 'xl-flow-link flow' in html  # data flowing into the active step


def test_done_and_failed():
    done = workflow_html(final_progress(SUMMARY), state="done")
    assert "Run complete" in done and done.count('xl-flow-node done') == 6 and "<b>187</b>" in done
    failed = workflow_html({"step": "analyse", "done": 1, "total": 30}, state="failed")
    assert "Run failed" in failed and 'xl-flow-node failed' in failed and 'xl-flow-link flow' not in failed


def test_numbers_only_no_injection():
    html = workflow_html({"step": "decide", "done": "<script>", "total": 10, "counts": {"sent": "<img onerror=x>"}})
    assert "<script>" not in html and "onerror" not in html


def test_replay_frames_skip_seen_steps():
    frames = replay_frames(SUMMARY, {"ingest", "stage", "match"})
    assert [f["step"] for f in frames] == ["analyse", "decide", "report"]
    assert frames[1]["done"] == frames[1]["total"] == 300
