"""Workbook and CSV outputs (brief section 7)."""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from .models import Stage

_RISKY = ("=", "+", "-", "@", "\t", "\r")


def safe_cell(value):
    """Spreadsheet formula-injection guard: customer email text must never become a formula."""
    if isinstance(value, str) and value.startswith(_RISKY):
        try:
            float(value)
            return value
        except ValueError:
            return "'" + value
    return value


STAGE_SHEETS = {Stage.INITIAL: "Initial", Stage.R1: "R1", Stage.R2: "R2", Stage.R3: "R3", Stage.ESCALATION: "Escalation"}
STAGE_COLUMNS = ["source_row", "customer_name", "customer_email", "document_number", "amount", "due_date", "aging_days", "stage_label"]
RESPONSE_COLUMNS = ["document_number", "customer_name", "stage_label", "match_confidence", "messages_found", "classification",
                    "confidence", "summary", "key_reason", "promised_payment_date", "amount_mentioned", "dispute_details",
                    "requested_action", "evidence_quote", "analyzer"]
FINAL_COLUMNS = ["source_row", "document_number", "customer_name", "customer_email", "amount", "due_date", "aging_days",
                 "stage_label", "response_status", "classification", "response_summary", "human_review_needed",
                 "review_reason_codes", "review_reason", "final_action", "action_detail", "artifact",
                 "review_decision", "reviewed_by", "reviewed_at"]


def write_outputs(records: list[dict], summary: dict, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    df = pd.DataFrame(records)
    for col in set(FINAL_COLUMNS + RESPONSE_COLUMNS + STAGE_COLUMNS) - set(df.columns):
        df[col] = None
    df = df.map(safe_cell)

    sheets: dict[str, pd.DataFrame] = {}
    for stage, name in STAGE_SHEETS.items():
        part = df[df["stage"] == stage.value][STAGE_COLUMNS]
        sheets[name] = part
        part.to_csv(out_dir / f"stage_{name.lower()}.csv", index=False)
    sheets["Responses"] = df[df["messages_found"].fillna(0) > 0][RESPONSE_COLUMNS]
    sheets["Final_Actions"] = df[FINAL_COLUMNS]
    sheets["Ignored"] = df[df["final_action"].isin(["IGNORED", "FAILED"]) & df["stage"].isna()][
        ["source_row", "document_number", "customer_name", "aging_days", "final_action", "review_reason_codes", "action_detail"]]
    sheets["Run_Summary"] = pd.DataFrame([{"metric": k, "value": str(v)} for k, v in summary.items()])

    sheets["Responses"].to_csv(out_dir / "responses.csv", index=False)
    sheets["Final_Actions"].to_csv(out_dir / "final_actions.csv", index=False)

    path = out_dir / "results.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, frame in sheets.items():
            frame.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max((len(str(c.value)) for c in col[:200] if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 60)
    return path
