import io

import pytest

pd = pytest.importorskip("pandas")

from collections_agent.ui.sheets import (  # noqa: E402
    DECISIONS, FINAL_SHEET, upload_fingerprint, REVIEW_SHEET, STAGE_SHEETS, SUMMARY_LABELS, amount_stats, awaiting_count,
    changed_decisions, fill_awaiting, final_table, read_ar_preview, review_table, stage_table,
)


def rec(doc, stage="R1", final="SENT", **kw):
    base = {"source_row": 2, "document_number": doc, "customer_name": "Acme", "customer_email": "a@acme.example",
            "amount": 100.0, "due_date": "2026-03-01", "aging_days": 6, "stage": stage, "stage_label": stage,
            "final_action": final}
    return {**base, **kw}


RECORDS = [
    rec("INV-INIT", "INITIAL"), rec("INV-R1", "R1"), rec("INV-R2", "R2"), rec("INV-R3", "R3"),
    rec("INV-ESC", "ESCALATION"),
    rec("INV-DRAFT", "R2", "DRAFTED", classification=None, response_summary=None),
    rec("INV-HELD", "R3", "DRAFTED", classification="DISPUTE", review_decision="HOLD", reviewed_by="Ann"),
    rec("INV-SENT", "R1", "SENT", classification="PAYMENT_PROMISED", review_decision="APPROVE", reviewed_by="Ann"),
    rec("INV-IGN", None, "IGNORED", amount=None, stage_label=None, aging_days=0),
]


def test_constants_match_addin():
    assert STAGE_SHEETS == [("INITIAL", "CA Initial"), ("R1", "CA R1"), ("R2", "CA R2"), ("R3", "CA R3"),
                            ("ESCALATION", "CA Escalation")]
    assert (FINAL_SHEET, REVIEW_SHEET, DECISIONS) == ("CA Final Actions", "CA Review", ("APPROVE", "HOLD"))
    assert len(SUMMARY_LABELS) == 12 and SUMMARY_LABELS[0] == ("as_of_date", "As of date")


def test_stage_table_columns():
    df = stage_table(RECORDS, "R1")
    assert list(df.columns) == ["Source Row", "Customer Name", "Customer Email", "Document Number", "Amount",
                                "Due Date", "Aging Days", "Final Action"]
    assert set(df["Document Number"]) == {"INV-R1", "INV-SENT"}


def test_final_table_columns():
    df = final_table(RECORDS)
    assert list(df.columns) == ["Source Row", "Document Number", "Customer Name", "Stage", "Aging Days", "Response",
                                "Classification", "Summary", "Human Review Needed", "Review Reason", "Final Action",
                                "Detail", "Reviewed By"]
    assert len(df) == len(RECORDS)


def test_missing_values_blank_not_nan():
    df = final_table(RECORDS).set_index("Document Number")
    assert df.loc["INV-IGN", "Stage"] == "" and df.loc["INV-DRAFT", "Summary"] == ""
    ign = stage_table([rec("X", "R1", amount=None)], "R1")
    assert ign.loc[0, "Amount"] is None


def test_review_table_status_and_editable():
    df = review_table(RECORDS).set_index("Document Number")
    assert df.loc["INV-DRAFT", "Status"] == "Awaiting review" and df.loc["INV-DRAFT", "Decision"] == ""
    assert df.loc["INV-HELD", "Status"] == "Held by Ann" and df.loc["INV-HELD", "Decision"] == "HOLD"
    assert df.loc["INV-SENT", "Status"] == "SENT (released by Ann)"
    assert df["_editable"].to_dict() == {"INV-DRAFT": True, "INV-HELD": True, "INV-SENT": False}
    assert df.loc["INV-DRAFT", "Classification"] == "No reply"
    assert list(df.reset_index().columns)[:10] == ["Document Number", "Customer Name", "Stage", "Amount",
                                                   "Days Overdue", "Classification", "Reply Summary",
                                                   "Promised Date", "Review Reason", "Decision"]


def test_awaiting_count():
    assert awaiting_count(RECORDS) == 1


def test_fill_awaiting_only_blank_editable():
    df = fill_awaiting(review_table(RECORDS), "APPROVE").set_index("Document Number")
    assert df["Decision"].to_dict() == {"INV-DRAFT": "APPROVE", "INV-HELD": "HOLD", "INV-SENT": "APPROVE"}


def test_changed_decisions_only_changes():
    orig = review_table(RECORDS)
    ed = orig.copy()
    ed.loc[ed["Document Number"] == "INV-HELD", "Decision"] = "approve"
    assert changed_decisions(orig, ed) == ({"INV-HELD": "APPROVE"}, [])


def test_changed_decisions_invalid_and_locked():
    orig = review_table(RECORDS)
    ed = orig.copy()
    ed.loc[ed["Document Number"] == "INV-DRAFT", "Decision"] = "maybe"
    ed.loc[ed["Document Number"] == "INV-SENT", "Decision"] = "HOLD"
    assert changed_decisions(orig, ed) == ({}, ['INV-DRAFT: "MAYBE"'])


def test_changed_decisions_none():
    orig = review_table(RECORDS)
    assert changed_decisions(orig, orig.copy()) == ({}, [])


def test_amount_stats_skips_none():
    assert amount_stats([{"Amount": 10.5}, {"Amount": None}, {"Amount": 4}, {"Other": 1}]) == (14.5, 2)


def test_ar_preview_named_sheet(dataset):
    name, df = read_ar_preview(dataset.read_bytes())
    assert name == "AR_Data" and len(df) >= 300
    assert df["Due Date"].iloc[0] == "2026-01-18"  # dates as YYYY-MM-DD, no time part


def test_ar_preview_first_sheet_fallback():
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.title = "Sheet1"
    wb.active.append(["Document Number", "Amount"])
    wb.active.append(["INV-1", 5])
    buf = io.BytesIO()
    wb.save(buf)
    name, df = read_ar_preview(buf.getvalue())
    assert name == "Sheet1" and df.loc[0, "Document Number"] == "INV-1"


@pytest.mark.parametrize("data", [b"nope", b"PK\x03\x04junk"])
def test_ar_preview_rejects_non_xlsx(data):
    with pytest.raises(ValueError, match="upload an .xlsx workbook"):
        read_ar_preview(data)


def test_upload_fingerprint_sees_content_changes():
    assert upload_fingerprint("ar.xlsx", b"PK1") != upload_fingerprint("ar.xlsx", b"PK2")
    assert upload_fingerprint("ar.xlsx", b"PK1") == upload_fingerprint("ar.xlsx", b"PK1")
