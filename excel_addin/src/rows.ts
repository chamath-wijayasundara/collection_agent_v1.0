/** Pure table shaping for the sheets the add-in writes (unit-tested; no Office calls here). */
import type { Decision, RunRecord } from "./types";

export const STAGE_SHEETS: { stage: string; sheet: string }[] = [
  { stage: "INITIAL", sheet: "CA Initial" },
  { stage: "R1", sheet: "CA R1" },
  { stage: "R2", sheet: "CA R2" },
  { stage: "R3", sheet: "CA R3" },
  { stage: "ESCALATION", sheet: "CA Escalation" },
];
export const FINAL_SHEET = "CA Final Actions";
export const REVIEW_SHEET = "CA Review";
export const DECISION_HEADER = "Decision";
export const DECISION_VALUES: Decision[] = ["APPROVE", "HOLD"];

export type Cell = string | number;
export type Table = Cell[][];

// Leading characters Excel may read as a formula, including the fullwidth forms and the minus sign.
const RISKY = /^[=+\-@\t\r\u{FF1D}\u{FF0B}\u{FF0D}\u{FF20}\u{2212}]/u;

/** Text from customer email or the model must never become a formula, even if a cell loses its text format. */
export function safeText(value: unknown): Cell {
  if (value === null || value === undefined) return "";
  if (typeof value === "number") return Number.isFinite(value) ? value : "";
  const text = String(value).slice(0, 32_000);
  if (RISKY.test(text) && !/^[-+]?\d+(\.\d+)?$/.test(text)) return "'" + text;
  return text;
}

const row = (values: unknown[]): Cell[] => values.map(safeText);

export function stageTable(records: RunRecord[], stage: string): Table {
  const header = ["Source Row", "Customer Name", "Customer Email", "Document Number", "Amount", "Due Date", "Aging Days", "Final Action"];
  const rows = records
    .filter((r) => r.stage === stage)
    .map((r) => row([r.source_row, r.customer_name, r.customer_email, r.document_number, r.amount, r.due_date, r.aging_days, r.final_action]));
  return [header, ...rows];
}

export function finalTable(records: RunRecord[]): Table {
  const header = ["Source Row", "Document Number", "Customer Name", "Stage", "Aging Days", "Response", "Classification",
    "Summary", "Human Review Needed", "Review Reason", "Final Action", "Detail", "Reviewed By"];
  return [header, ...records.map((r) => row([r.source_row, r.document_number, r.customer_name, r.stage_label, r.aging_days,
    r.response_status, r.classification, r.response_summary, r.human_review_needed, r.review_reason, r.final_action,
    r.action_detail, r.reviewed_by]))];
}

/** Drafts awaiting review plus already-reviewed rows; the Decision column is the only editable one. */
export function reviewTable(records: RunRecord[]): Table {
  const header = ["Document Number", "Customer Name", "Stage", "Amount", "Days Overdue", "Classification", "Reply Summary",
    "Promised Date", "Review Reason", DECISION_HEADER, "Status"];
  const rows = records.filter((r) => r.final_action === "DRAFTED" || r.review_decision);
  return [header, ...rows.map((r) => {
    const awaiting = r.final_action === "DRAFTED" && r.review_decision !== "HOLD";
    const status = r.final_action === "DRAFTED"
      ? (r.review_decision === "HOLD" ? `Held by ${r.reviewed_by ?? "?"}` : "Awaiting review")
      : `${r.final_action} (released by ${r.reviewed_by ?? "?"})`;
    return row([r.document_number, r.customer_name, r.stage_label, r.amount, r.aging_days, r.classification ?? "No reply",
      r.response_summary, r.promised_payment_date, r.review_reason, awaiting ? "" : (r.review_decision ?? ""), status]);
  })];
}

/** Reads reviewer decisions back from the CA Review sheet's values; blank cells are skipped. */
export function parseDecisions(values: unknown[][]): { decisions: Record<string, Decision>; invalid: string[] } {
  const [header, ...rows] = values;
  const docCol = header?.indexOf("Document Number") ?? -1;
  const decCol = header?.indexOf(DECISION_HEADER) ?? -1;
  if (docCol < 0 || decCol < 0) throw new Error(`The ${REVIEW_SHEET} sheet is missing its header row; run collections again.`);
  const decisions: Record<string, Decision> = {};
  const invalid: string[] = [];
  for (const r of rows) {
    const doc = String(r[docCol] ?? "").trim();
    const raw = String(r[decCol] ?? "").trim().toUpperCase();
    if (!doc || !raw) continue;
    if ((DECISION_VALUES as string[]).includes(raw)) decisions[doc] = raw as Decision;
    else invalid.push(`${doc}: "${raw}"`);
  }
  return { decisions, invalid };
}

export function columnLetter(n: number): string {
  let out = "";
  for (let i = n; i > 0; i = Math.floor((i - 1) / 26)) out = String.fromCharCode(65 + ((i - 1) % 26)) + out;
  return out;
}
