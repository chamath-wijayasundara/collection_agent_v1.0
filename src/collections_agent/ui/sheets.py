"""Table shaping for the UI's sheets: a port of excel_addin/src/rows.ts, so Excel and the browser match.

Pure functions over the API's run records; no Streamlit and no business rules here.
"""
from __future__ import annotations

import hashlib
import io
import math

import pandas as pd

STAGE_SHEETS: list[tuple[str, str]] = [
    ("INITIAL", "CA Initial"), ("R1", "CA R1"), ("R2", "CA R2"), ("R3", "CA R3"), ("ESCALATION", "CA Escalation"),
]
FINAL_SHEET = "CA Final Actions"
REVIEW_SHEET = "CA Review"
DECISION_HEADER = "Decision"
DECISIONS = ("APPROVE", "HOLD")
EDITABLE = "_editable"

SUMMARY_LABELS: list[tuple[str, str]] = [
    ("as_of_date", "As of date"), ("analyzer", "Analyzer"), ("stage_initial", "Initial"), ("stage_r1", "1st reminder"),
    ("stage_r2", "2nd reminder"), ("stage_r3", "3rd reminder"), ("stage_escalation", "Escalation"),
    ("responses_matched", "Replies matched"), ("action_sent", "Sent (test mode)"), ("action_drafted", "Drafts for review"),
    ("action_ignored", "Ignored"), ("action_failed", "Failed"),
]

NUMERIC = {"Source Row", "Amount", "Aging Days", "Days Overdue"}

STAGE_COLUMNS = ["Source Row", "Customer Name", "Customer Email", "Document Number", "Amount", "Due Date",
                 "Aging Days", "Final Action"]
FINAL_COLUMNS = ["Source Row", "Document Number", "Customer Name", "Stage", "Aging Days", "Response",
                 "Classification", "Summary", "Human Review Needed", "Review Reason", "Final Action", "Detail",
                 "Reviewed By"]
REVIEW_COLUMNS = ["Document Number", "Customer Name", "Stage", "Amount", "Days Overdue", "Classification",
                  "Reply Summary", "Promised Date", "Review Reason", DECISION_HEADER, "Status"]


def _missing(v) -> bool:
    return v is None or (isinstance(v, float) and math.isnan(v))


def _cell(column: str, v):
    if _missing(v):
        return None if column in NUMERIC else ""
    return v if column in NUMERIC else (v if isinstance(v, (int, float)) and not isinstance(v, bool) else str(v))


def _frame(columns: list[str], rows: list[list]) -> pd.DataFrame:
    cleaned = [[_cell(c, v) for c, v in zip(columns, r)] for r in rows]
    return pd.DataFrame(cleaned, columns=columns, dtype=object)


def stage_table(records: list[dict], stage: str) -> pd.DataFrame:
    rows = [[r.get("source_row"), r.get("customer_name"), r.get("customer_email"), r.get("document_number"),
             r.get("amount"), r.get("due_date"), r.get("aging_days"), r.get("final_action")]
            for r in records if r.get("stage") == stage]
    return _frame(STAGE_COLUMNS, rows)


def final_table(records: list[dict]) -> pd.DataFrame:
    rows = [[r.get("source_row"), r.get("document_number"), r.get("customer_name"), r.get("stage_label"),
             r.get("aging_days"), r.get("response_status"), r.get("classification"), r.get("response_summary"),
             r.get("human_review_needed"), r.get("review_reason"), r.get("final_action"), r.get("action_detail"),
             r.get("reviewed_by")] for r in records]
    return _frame(FINAL_COLUMNS, rows)


def _status(r: dict) -> str:
    who = r.get("reviewed_by") or "?"
    if r.get("final_action") == "DRAFTED":
        return f"Held by {who}" if r.get("review_decision") == "HOLD" else "Awaiting review"
    return f"{r.get('final_action')} (released by {who})"


def review_table(records: list[dict]) -> pd.DataFrame:
    """Drafts plus already-reviewed rows. Decision is editable on every row still DRAFTED (held rows included)."""
    picked = [r for r in records if r.get("final_action") == "DRAFTED" or r.get("review_decision")]
    rows = []
    for r in picked:
        awaiting = r.get("final_action") == "DRAFTED" and r.get("review_decision") != "HOLD"
        rows.append([r.get("document_number"), r.get("customer_name"), r.get("stage_label"), r.get("amount"),
                     r.get("aging_days"), r.get("classification") or "No reply", r.get("response_summary"),
                     r.get("promised_payment_date"), r.get("review_reason"),
                     "" if awaiting else (r.get("review_decision") or ""), _status(r)])
    df = _frame(REVIEW_COLUMNS, rows)
    df[EDITABLE] = [r.get("final_action") == "DRAFTED" for r in picked]
    return df


def awaiting_count(records: list[dict]) -> int:
    return sum(1 for r in records if r.get("final_action") == "DRAFTED" and r.get("review_decision") != "HOLD")


def fill_awaiting(df: pd.DataFrame, decision: str) -> pd.DataFrame:
    out = df.copy()
    blank = out[DECISION_HEADER].fillna("").astype(str).str.strip() == ""
    out.loc[out[EDITABLE].astype(bool) & blank, DECISION_HEADER] = decision
    return out


def changed_decisions(original: pd.DataFrame, edited: pd.DataFrame) -> tuple[dict[str, str], list[str]]:
    """Decisions the reviewer actually changed, on rows still awaiting a release; plus invalid values."""
    before = {str(d): ("" if _missing(v) else str(v).strip().upper())
              for d, v in zip(original["Document Number"], original[DECISION_HEADER])}
    decisions: dict[str, str] = {}
    invalid: list[str] = []
    for doc, raw, editable in zip(edited["Document Number"], edited[DECISION_HEADER], edited[EDITABLE]):
        doc = str(doc).strip()
        value = "" if _missing(raw) else str(raw).strip().upper()
        if not doc or not bool(editable) or not value or value == before.get(doc, ""):
            continue
        if value in DECISIONS:
            decisions[doc] = value
        else:
            invalid.append(f'{doc}: "{value}"')
    return decisions, invalid


def amount_stats(rows: list[dict]) -> tuple[float, int]:
    values = [float(r["Amount"]) for r in rows
              if isinstance(r.get("Amount"), (int, float)) and not _missing(r.get("Amount"))]
    return sum(values), len(values)


def upload_fingerprint(name: str, data: bytes) -> str:
    """Identifies an upload by name and content, so a re-saved file with the same name counts as new."""
    return f"{name}:{len(data)}:{hashlib.sha1(data).hexdigest()}"


def read_ar_preview(data: bytes) -> tuple[str, pd.DataFrame]:
    """The uploaded workbook as it is: the AR_Data sheet (any case), else the first sheet."""
    if not data.startswith(b"PK"):
        raise ValueError("upload an .xlsx workbook")
    try:
        book = pd.ExcelFile(io.BytesIO(data), engine="openpyxl")
        name = next((s for s in book.sheet_names if s.strip().lower() == "ar_data"), book.sheet_names[0])
        df = pd.read_excel(book, sheet_name=name)
    except Exception:  # noqa: BLE001 - anything openpyxl can't read is "not a workbook" to the user
        raise ValueError("upload an .xlsx workbook") from None
    for col in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            df[col] = df[col].dt.strftime("%Y-%m-%d").where(df[col].notna(), "")
    return name, df
