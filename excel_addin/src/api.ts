import type { ReleaseResult, RunState } from "./types";

/** Same-origin path: Vite (dev) or the host (prod) forwards /api to the Python API. */
export const API_BASE = "/api";
const TIMEOUT_MS = 30_000;

export class ApiError extends Error {
  constructor(readonly status: number, message: string) {
    super(message);
    this.name = "ApiError";
  }
}

async function request<T>(path: string, init: RequestInit = {}, timeoutMs = TIMEOUT_MS): Promise<T> {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const res = await fetch(API_BASE + path, { ...init, signal: ctrl.signal });
    const text = await res.text();
    const body = text ? JSON.parse(text) : {};
    if (!res.ok) throw new ApiError(res.status, typeof body.detail === "string" ? body.detail : `HTTP ${res.status}`);
    return body as T;
  } catch (e) {
    if (e instanceof DOMException && e.name === "AbortError") throw new ApiError(0, `Request timed out after ${timeoutMs / 1000} s`);
    if (e instanceof ApiError) throw e;
    throw new ApiError(0, `Cannot reach the Collections API (${e instanceof Error ? e.message : String(e)})`);
  } finally {
    clearTimeout(timer);
  }
}

export const health = () => request<{ status: string; test_mode: boolean; llm_configured: boolean }>("/health", {}, 4_000);

export function startRun(workbook: Blob, analyzer: string): Promise<RunState> {
  const form = new FormData();
  form.append("file", workbook, "workbook.xlsx");
  form.append("analyzer", analyzer);
  return request<RunState>("/runs", { method: "POST", body: form }, 300_000);
}

export const getRun = (runId: string) => request<RunState>(`/runs/${encodeURIComponent(runId)}`);

export function release(runId: string, reviewer: string, decisions: Record<string, string>): Promise<ReleaseResult> {
  return request<ReleaseResult>(`/runs/${encodeURIComponent(runId)}/release`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ reviewer, decisions }),
  });
}

export const fileUrl = (runId: string, name: string) => `${API_BASE}/runs/${encodeURIComponent(runId)}/files/${name}`;

/** Polls until the run leaves "running" (LLM runs can take a few minutes). */
export async function waitForRun(runId: string, onTick: (s: RunState) => void, intervalMs = 1500, maxMs = 15 * 60_000): Promise<RunState> {
  const end = Date.now() + maxMs;
  for (;;) {
    const state = await getRun(runId);
    onTick(state);
    if (state.status !== "running") return state;
    if (Date.now() > end) throw new ApiError(0, "The run is taking too long; check the API logs.");
    await new Promise((r) => setTimeout(r, intervalMs));
  }
}
