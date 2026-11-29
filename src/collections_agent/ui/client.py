"""HTTP client for the Collections API. The Streamlit UI reaches the engine only through this."""
from __future__ import annotations

import os
import time
from datetime import date
from typing import Callable
from urllib.parse import quote

import httpx


class ApiError(Exception):
    def __init__(self, status: int, message: str):
        super().__init__(message)
        self.status = status
        self.message = message


def _seg(value: str) -> str:
    return quote(str(value), safe="")


class CollectionsClient:
    def __init__(self, base_url: str | None = None, *, transport: httpx.BaseTransport | None = None,
                 timeout_s: float = 30.0):
        self.base_url = (base_url or os.getenv("COLLECTIONS_API_URL", "http://127.0.0.1:8000")).rstrip("/")
        self._transport = transport
        self._timeout_s = timeout_s

    def _request(self, method: str, path: str, *, timeout_s: float | None = None, **kw) -> httpx.Response:
        t = timeout_s or self._timeout_s
        try:
            with httpx.Client(base_url=self.base_url, transport=self._transport, timeout=t) as http:
                res = http.request(method, path, **kw)
        except httpx.TimeoutException:
            raise ApiError(0, f"Request timed out after {t:g} s") from None
        except httpx.HTTPError as exc:
            raise ApiError(0, f"Cannot reach the Collections API ({exc})") from None
        if res.is_success:
            return res
        try:
            detail = res.json().get("detail")
        except (ValueError, AttributeError):
            detail = None
        raise ApiError(res.status_code, detail if isinstance(detail, str) else f"HTTP {res.status_code}")

    def health(self) -> dict:
        return self._request("GET", "/health", timeout_s=4).json()

    def start_run(self, workbook: bytes, filename: str, analyzer: str, as_of: date | None = None) -> dict:
        data = {"analyzer": analyzer}
        if as_of:
            data["as_of"] = as_of.isoformat()
        files = {"file": (filename, workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}
        return self._request("POST", "/runs", files=files, data=data, timeout_s=300).json()

    def get_run(self, run_id: str) -> dict:
        return self._request("GET", f"/runs/{_seg(run_id)}").json()

    def wait_for_run(self, run_id: str, on_tick: Callable[[dict], None] | None = None, interval_s: float = 1.5,
                     max_s: float = 900, sleep: Callable[[float], None] = time.sleep) -> dict:
        end = time.monotonic() + max_s
        while True:
            state = self.get_run(run_id)
            if on_tick:
                on_tick(state)
            if state.get("status") != "running":
                return state
            if time.monotonic() >= end:
                raise ApiError(0, "The run is taking too long; check the API logs.")
            sleep(interval_s)

    def get_draft(self, run_id: str, doc: str) -> dict:
        return self._request("GET", f"/runs/{_seg(run_id)}/drafts/{_seg(doc)}").json()

    def release(self, run_id: str, reviewer: str, decisions: dict[str, str]) -> dict:
        return self._request("POST", f"/runs/{_seg(run_id)}/release",
                             json={"reviewer": reviewer, "decisions": decisions}).json()

    def list_runs(self, limit: int = 20) -> list[dict]:
        return self._request("GET", "/runs", params={"limit": limit}).json()["runs"]

    def download(self, run_id: str, name: str) -> bytes:
        return self._request("GET", f"/runs/{_seg(run_id)}/files/{_seg(name)}").content
