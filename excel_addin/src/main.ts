import { ApiError, fileUrl, health, release, startRun, waitForRun } from "./api";
import { activate, readReviewValues, readWorkbook, renderSheet } from "./excel";
import { DECISION_HEADER, FINAL_SHEET, finalTable, parseDecisions, REVIEW_SHEET, reviewTable, STAGE_SHEETS, stageTable } from "./rows";
import type { RunRecord, Summary } from "./types";

const RUN_SETTING = "collectionsAgentRunId";
const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

const SUMMARY_LABELS: [string, string][] = [
  ["as_of_date", "As of date"], ["analyzer", "Analyzer"], ["stage_initial", "Initial"], ["stage_r1", "1st reminder"],
  ["stage_r2", "2nd reminder"], ["stage_r3", "3rd reminder"], ["stage_escalation", "Escalation"],
  ["responses_matched", "Replies matched"], ["action_sent", "Sent (test mode)"], ["action_drafted", "Drafts for review"],
  ["action_ignored", "Ignored"], ["action_failed", "Failed"],
];

function setError(message = ""): void {
  $("error").textContent = message;
}

function busy(on: boolean): void {
  for (const id of ["run", "release"]) ($(id) as HTMLButtonElement).disabled = on;
}

function showSummary(runId: string, summary: Summary): void {
  const dl = $("summary");
  dl.replaceChildren();
  for (const [key, label] of SUMMARY_LABELS) {
    const dt = document.createElement("dt");
    dt.textContent = label;
    const dd = document.createElement("dd");
    dd.textContent = String(summary[key] ?? "-"); // textContent only: never render server text as HTML
    dl.append(dt, dd);
  }
  ($("download") as HTMLAnchorElement).href = fileUrl(runId, "results.xlsx");
  $("summary-section").hidden = false;
  $("review-section").hidden = Number(summary.action_drafted ?? 0) === 0;
}

async function renderAll(records: RunRecord[]): Promise<void> {
  for (const { stage, sheet } of STAGE_SHEETS) await renderSheet(sheet, stageTable(records, stage));
  await renderSheet(FINAL_SHEET, finalTable(records));
  const review = reviewTable(records);
  await renderSheet(REVIEW_SHEET, review, { editableColumn: (review[0] as string[]).indexOf(DECISION_HEADER) });
}

function remember(runId: string): void {
  Office.context.document.settings.set(RUN_SETTING, runId);
  Office.context.document.settings.saveAsync();
}

let currentRun: string | null = null;

async function onRun(): Promise<void> {
  setError();
  busy(true);
  const progress = $("progress");
  try {
    progress.textContent = "Reading the workbook…";
    const workbook = await readWorkbook();
    progress.textContent = "Uploading…";
    const started = await startRun(workbook, ($("analyzer") as HTMLSelectElement).value);
    currentRun = started.run_id;
    remember(started.run_id);
    const t0 = Date.now();
    const done = await waitForRun(started.run_id, () => {
      progress.textContent = `Processing (stages, replies, decisions)… ${Math.round((Date.now() - t0) / 1000)} s`;
    });
    if (done.status === "failed") throw new Error(done.error ?? "The run failed");
    progress.textContent = "Writing result sheets…";
    await renderAll(done.records ?? []);
    showSummary(done.run_id, done.summary ?? {});
    progress.textContent = `Run ${done.run_id} finished.`;
    if (Number(done.summary?.action_drafted ?? 0) > 0) await activate(REVIEW_SHEET);
  } catch (e) {
    progress.textContent = "";
    setError(e instanceof Error ? e.message : String(e));
  } finally {
    busy(false);
  }
}

async function onRelease(): Promise<void> {
  setError();
  const out = $("release-result");
  out.textContent = "";
  const reviewer = ($("reviewer") as HTMLInputElement).value.trim();
  if (!currentRun) return setError("Run collections first.");
  if (!reviewer) return setError("Enter your name: releases are recorded against the reviewer.");
  busy(true);
  try {
    const { decisions, invalid } = parseDecisions(await readReviewValues());
    if (invalid.length) throw new Error(`Fix these decisions (APPROVE or HOLD only): ${invalid.join(", ")}`);
    const count = Object.keys(decisions).length;
    if (count === 0) throw new Error(`Set APPROVE or HOLD in the ${DECISION_HEADER} column of ${REVIEW_SHEET} first.`);
    const result = await release(currentRun, reviewer, decisions);
    const sent = result.applied.filter((a) => a.final_action === "SENT").length;
    const held = result.applied.length - sent;
    out.textContent = `Released ${sent}, held ${held}.` + (result.errors.length ? ` Not applied: ${result.errors.map((e) => `${e.document_number} (${e.error})`).join("; ")}` : "");
    const state = await waitForRun(currentRun, () => undefined);
    await renderAll(state.records ?? []);
    showSummary(currentRun, state.summary ?? result.summary);
  } catch (e) {
    setError(e instanceof Error ? e.message : String(e));
  } finally {
    busy(false);
  }
}

async function start(): Promise<void> {
  $("run").addEventListener("click", () => void onRun());
  $("release").addEventListener("click", () => void onRelease());
  const saved = Office.context.document.settings.get(RUN_SETTING);
  if (typeof saved === "string") currentRun = saved;
  try {
    const h = await health();
    $("mode").textContent = `TEST MODE · ${h.llm_configured ? "LLM configured" : "no LLM key: rules analyzer"}`;
  } catch (e) {
    $("mode").textContent = "API not reachable";
    setError(e instanceof ApiError ? `${e.message}. Start it with: uv run collections-api` : String(e));
  }
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Excel) {
    setError("This add-in runs in Excel.");
    return;
  }
  void start();
});
