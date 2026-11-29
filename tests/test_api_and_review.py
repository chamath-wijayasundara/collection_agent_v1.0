import time
from email import message_from_bytes

import pytest
from fastapi.testclient import TestClient

from .conftest import DATASET, INBOX


@pytest.fixture()
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("COLLECTIONS_DATA", str(tmp_path / "api"))
    monkeypatch.setenv("COLLECTIONS_INBOX", str(INBOX))
    from collections_agent import api

    return TestClient(api.app)


def _wait(client, run_id, timeout=60):
    end = time.time() + timeout
    while time.time() < end:
        body = client.get(f"/runs/{run_id}").json()
        if body["status"] != "running":
            return body
        time.sleep(0.2)
    raise AssertionError("run did not finish")


def _start(client):
    r = client.post("/runs", files={"file": ("ar.xlsx", DATASET.read_bytes())}, data={"analyzer": "rules"})
    assert r.status_code == 202
    return r.json()["run_id"]


def test_health(client):
    assert client.get("/health").json()["test_mode"] is True


def test_upload_validation(client):
    assert client.post("/runs", files={"file": ("x.xlsx", b"not a zip")}).status_code == 415
    assert client.post("/runs", files={"file": ("x.xlsx", b"PK..")}, data={"analyzer": "gpt"}).status_code == 422
    assert client.get("/runs/../../etc").status_code == 404
    assert client.get("/runs/nope-000000").status_code == 404


def test_run_review_release_flow(client):
    run_id = _start(client)
    body = _wait(client, run_id)
    assert body["status"] == "done"
    assert body["summary"]["action_drafted"] == 29 and body["summary"]["action_sent"] == 187

    draft = client.get(f"/runs/{run_id}/drafts/INV-2026-10010").json()
    assert "INV-2026-10010" in draft["subject"] and draft["review_notes"]

    r = client.post(f"/runs/{run_id}/release", json={
        "reviewer": "A. Reviewer",
        "decisions": {"INV-2026-10010": "approve", "INV-2026-10199": "HOLD", "INV-2026-10204": "APPROVE", "INV-2026-10137": "maybe"},
    }).json()
    assert {a["document_number"]: a["final_action"] for a in r["applied"]} == {"INV-2026-10010": "SENT", "INV-2026-10199": "DRAFTED"}
    assert {e["document_number"] for e in r["errors"]} == {"INV-2026-10204", "INV-2026-10137"}  # already sent / bad value
    assert r["summary"]["action_sent"] == 188 and r["summary"]["action_drafted"] == 28

    recs = {x["document_number"]: x for x in client.get(f"/runs/{run_id}").json()["records"]}
    assert recs["INV-2026-10010"]["reviewed_by"] == "A. Reviewer"
    assert recs["INV-2026-10199"]["review_decision"] == "HOLD"
    sent = message_from_bytes(open(recs["INV-2026-10010"]["artifact"], "rb").read())
    assert sent["X-Unsent"] is None and sent["X-Review-Note-1"] is None and sent["To"] == "ar@lumenretailllc.example.com"

    again = client.post(f"/runs/{run_id}/release", json={"reviewer": "A. Reviewer", "decisions": {"INV-2026-10010": "APPROVE"}}).json()
    assert again["errors"] and not again["applied"]  # cannot release twice

    xlsx = client.get(f"/runs/{run_id}/files/results.xlsx")
    assert xlsx.status_code == 200 and xlsx.content.startswith(b"PK")
    assert client.get(f"/runs/{run_id}/files/run.json").status_code == 404


def test_release_requires_reviewer(client):
    run_id = _start(client)
    _wait(client, run_id)
    assert client.post(f"/runs/{run_id}/release", json={"reviewer": " ", "decisions": {}}).status_code == 422
