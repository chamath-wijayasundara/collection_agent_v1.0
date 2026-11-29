import json

import pytest

httpx = pytest.importorskip("httpx")

from collections_agent.ui.client import ApiError, CollectionsClient  # noqa: E402


def make(handler, **kw):
    return CollectionsClient("http://api/", transport=httpx.MockTransport(handler), **kw)


def test_base_url_trailing_slash_removed():
    assert make(lambda r: httpx.Response(200, json={})).base_url == "http://api"


def test_error_detail_mapped():
    client = make(lambda r: httpx.Response(422, json={"detail": "reviewer is required"}))
    with pytest.raises(ApiError) as e:
        client.release("r1", "x", {})
    assert e.value.status == 422 and str(e.value) == "reviewer is required"


def test_non_string_detail():
    client = make(lambda r: httpx.Response(422, json={"detail": [{"loc": ["body"]}]}))
    with pytest.raises(ApiError) as e:
        client.get_run("r1")
    assert e.value.status == 422 and str(e.value) == "HTTP 422"


def test_unreachable():
    def handler(request):
        raise httpx.ConnectError("refused")
    with pytest.raises(ApiError) as e:
        make(handler).get_run("r1")
    assert e.value.status == 0 and str(e.value).startswith("Cannot reach the Collections API")


def test_timeout():
    def handler(request):
        raise httpx.ReadTimeout("t")
    with pytest.raises(ApiError) as e:
        make(handler).get_run("r1")
    assert str(e.value) == "Request timed out after 30 s"


def test_start_run_multipart():
    seen = {}

    def handler(request):
        seen["method"], seen["path"], seen["body"] = request.method, request.url.path, request.read()
        return httpx.Response(202, json={"run_id": "r1", "status": "running"})
    assert make(handler).start_run(b"PK..", "ar.xlsx", "rules")["run_id"] == "r1"
    assert seen["method"] == "POST" and seen["path"] == "/runs"
    assert b'name="analyzer"' in seen["body"] and b"rules" in seen["body"]
    assert b'name="as_of"' not in seen["body"]


def test_start_run_sends_as_of():
    from datetime import date
    seen = {}

    def handler(request):
        seen["body"] = request.read()
        return httpx.Response(202, json={"run_id": "r1"})
    make(handler).start_run(b"PK..", "ar.xlsx", "auto", date(2026, 3, 25))
    assert b'name="as_of"' in seen["body"] and b"2026-03-25" in seen["body"]


def test_wait_for_run_polls():
    states = iter(["running", "running", "done"])
    client = make(lambda r: httpx.Response(200, json={"run_id": "r1", "status": next(states)}))
    ticks, sleeps = [], []
    done = client.wait_for_run("r1", on_tick=ticks.append, sleep=sleeps.append)
    assert done["status"] == "done" and len(ticks) == 3 and sleeps == [1.5, 1.5]


def test_wait_for_run_times_out():
    client = make(lambda r: httpx.Response(200, json={"status": "running"}))
    with pytest.raises(ApiError) as e:
        client.wait_for_run("r1", max_s=0, sleep=lambda s: None)
    assert str(e.value) == "The run is taking too long; check the API logs."


def test_list_runs_unwraps():
    seen = {}

    def handler(request):
        seen["limit"] = request.url.params.get("limit")
        return httpx.Response(200, json={"runs": [{"run_id": "a"}]})
    assert make(handler).list_runs(5) == [{"run_id": "a"}] and seen["limit"] == "5"


def test_path_quoting():
    seen = {}

    def handler(request):
        seen["raw"] = request.url.raw_path
        return httpx.Response(200, json={})
    make(handler).get_draft("r1", "INV/../x")
    assert seen["raw"] == b"/runs/r1/drafts/INV%2F..%2Fx"


def test_release_body_and_download():
    seen = {}

    def handler(request):
        if request.method == "POST":
            seen["json"] = json.loads(request.read())
            return httpx.Response(200, json={"applied": [], "errors": [], "summary": {}})
        return httpx.Response(200, content=b"PKdata")
    client = make(handler)
    client.release("r1", "Ann", {"INV-1": "APPROVE"})
    assert seen["json"] == {"reviewer": "Ann", "decisions": {"INV-1": "APPROVE"}}
    assert client.download("r1", "results.xlsx") == b"PKdata"
