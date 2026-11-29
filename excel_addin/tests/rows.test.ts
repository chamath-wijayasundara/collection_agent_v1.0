import { describe, expect, it } from "vitest";
import { columnLetter, finalTable, parseDecisions, reviewTable, safeText, stageTable } from "../src/rows";
import type { RunRecord } from "../src/types";

const rec = (over: Partial<RunRecord>): RunRecord => ({
  source_row: 2, document_number: "INV-1", customer_name: "Acme", customer_email: "ar@acme.example.com", amount: 100,
  due_date: "2026-03-01", aging_days: 24, stage: "ESCALATION", stage_label: "Escalation", final_action: "SENT", ...over,
});

describe("safeText", () => {
  it("neutralises formula-like text, keeps numbers", () => {
    expect(safeText("=WEBSERVICE(\"http://x\")")).toBe("'=WEBSERVICE(\"http://x\")");
    expect(safeText("@SUM(A1)")).toBe("'@SUM(A1)");
    expect(safeText("\u{FF1D}1+1")).toBe("'\u{FF1D}1+1");
    expect(safeText("-12.5")).toBe("-12.5");
    expect(safeText(42)).toBe(42);
    expect(safeText(Number.NaN)).toBe("");
    expect(safeText(null)).toBe("");
    expect(safeText("plain text")).toBe("plain text");
  });
});

describe("tables", () => {
  const records = [
    rec({ document_number: "INV-1", stage: "INITIAL", stage_label: "Initial Reminder" }),
    rec({ document_number: "INV-2", final_action: "DRAFTED", classification: "DISPUTE_QUERY", response_summary: "=evil()" }),
    rec({ document_number: "INV-3", final_action: "SENT", review_decision: "APPROVE", reviewed_by: "Sam" }),
    rec({ document_number: "INV-4", final_action: "DRAFTED", review_decision: "HOLD", reviewed_by: "Sam" }),
    rec({ document_number: "CRD-5", stage: null, stage_label: null, final_action: "IGNORED" }),
  ];

  it("splits stages", () => {
    expect(stageTable(records, "INITIAL").map((r) => r[3])).toEqual(["Document Number", "INV-1"]);
    expect(stageTable(records, "ESCALATION")).toHaveLength(4);
  });

  it("final table has one row per record", () => {
    expect(finalTable(records)).toHaveLength(records.length + 1);
  });

  it("review table lists drafts and reviewed rows, sanitised", () => {
    const t = reviewTable(records);
    expect(t.slice(1).map((r) => r[0])).toEqual(["INV-2", "INV-3", "INV-4"]);
    expect(t[1]![6]).toBe("'=evil()");
    expect(t[1]![9]).toBe("");               // awaiting: decision blank
    expect(t[3]![9]).toBe("HOLD");
    expect(String(t[2]![10])).toContain("released by Sam");
  });
});

describe("parseDecisions", () => {
  const header = ["Document Number", "Customer Name", "Decision"];
  it("reads valid decisions and reports invalid ones", () => {
    const { decisions, invalid } = parseDecisions([header, ["INV-1", "A", "approve"], ["INV-2", "B", ""], ["INV-3", "C", "HOLD"], ["INV-4", "D", "yes"]]);
    expect(decisions).toEqual({ "INV-1": "APPROVE", "INV-3": "HOLD" });
    expect(invalid).toEqual(['INV-4: "YES"']);
  });
  it("rejects a sheet without its header", () => {
    expect(() => parseDecisions([["x"]])).toThrow(/header/);
  });
});

it("columnLetter", () => {
  expect([1, 26, 27, 52, 703].map(columnLetter)).toEqual(["A", "Z", "AA", "AZ", "AAA"]);
});
