from collections import Counter
from datetime import date

from openpyxl import Workbook

from collections_agent.eligibility import assign_stage, split_by_stage
from collections_agent.ingest import load_ar
from collections_agent.models import Action, Stage


def test_stage_rules_are_exact():
    assert assign_stage(0) is None
    assert assign_stage(4) is Stage.INITIAL
    assert assign_stage(6) is Stage.R1
    assert assign_stage(8) is Stage.R2
    assert assign_stage(10) is Stage.R3
    assert assign_stage(11) is Stage.ESCALATION
    assert assign_stage(250) is Stage.ESCALATION
    for between in (1, 2, 3, 5, 7, 9):
        assert assign_stage(between) is None


def test_dataset_oracle_counts(dataset):
    result = load_ar(dataset)
    assert result.as_of == date(2026, 3, 25)
    assert len(result.rows) == 300
    reasons = Counter(r.reason_code for r in result.rows if r.action is not None)
    assert reasons == {"NOT_OVERDUE": 74, "NON_INVOICE": 5, "BETWEEN_STAGES": 5}
    lists = split_by_stage(result.invoices)
    assert {s: len(v) for s, v in lists.items()} == {
        Stage.INITIAL: 1, Stage.R1: 2, Stage.R2: 5, Stage.R3: 6, Stage.ESCALATION: 202,
    }
    assert [i.document_number for i in lists[Stage.INITIAL]] == ["INV-2026-10204"]
    assert sorted(i.document_number for i in lists[Stage.R1]) == ["INV-2026-10010", "INV-2026-10145"]
    # one stage per invoice, and every row accounted for exactly once
    assert sum(len(v) for v in lists.values()) + sum(reasons.values()) == 300
    # aging recomputed from the As Of Date matches the workbook's cached formula values
    assert not [w for w in result.warnings if "cached Aging Days" in w]
    assert any("formula-driven" in w for w in result.warnings)


def test_open_credit_memo_is_attached(dataset):
    inv = {i.document_number: i for i in load_ar(dataset).invoices}
    assert inv["INV-2026-10152"].open_credits == ["CRD-2026-10009"]
    assert inv["INV-2026-10204"].open_credits == []


def test_dirty_rows_are_handled(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "AR_Data"
    ws.append(["Customer Name", "Customer Email", "Document Number", "Invoice Amount", "Issue Date", "Due Date", "Aging Days"])
    rows = [
        ("Good Co", "ar@good.example.com", " inv-1 ", "1,200.50", "2026-02-01", "2026-03-15", None),  # 2 lowercase/space/string amount
        (None, None, None, None, None, None, None),                                                 # blank row: skipped
        ("Good Co", "ar@good.example.com", "INV-1", 1200.5, "2026-02-01", "2026-03-15", None),      # 4 exact duplicate
        ("Bad Amt", "ar@bad.example.com", "INV-2", "n/a", None, "2026-03-15", None),               # 5 invalid amount
        ("Neg", "ar@neg.example.com", "INV-3", -5, None, "2026-03-15", None),                      # 6 non-positive
        ("No Due", "ar@nodue.example.com", "INV-4", 10, None, None, None),                          # 7 no due date, no aging
        ("Bad Mail", "not-an-email", "INV-5", 10, None, "2026-03-21", None),                       # 8 invalid email, aging 4
        ("Conflict", "ar@c.example.com", "INV-6", 10, None, "2026-03-15", None),                   # 9 kept, flagged
        ("Conflict", "ar@c.example.com", "INV-6", 99, None, "2026-03-15", None),                   # 10 conflicting dup
        ("Memo", "ar@c.example.com", "DBM-7", 10, None, "2026-03-15", None),                       # 11 debit memo
        ("", "", "", "", "", "", ""),                                                               # blank strings: skipped
        ("Cached", "ar@cached.example.com", "INV-8", 10, None, None, 6),                           # 13 cached aging used
        ("Future", "ar@f.example.com", "INV-9", 10, None, "2026-04-30", None),                     # 14 not overdue
    ]
    for r in rows:
        ws.append(list(r))
    controls = wb.create_sheet("Controls")
    controls.append(["Parameter", "Value"])
    controls.append(["As Of Date", "2026-03-25"])
    path = tmp_path / "dirty.xlsx"
    wb.save(path)

    result = load_ar(path)
    by_row = {r.source_row: r for r in result.rows}
    assert set(by_row) == {2, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14}
    assert by_row[2].action is None and by_row[2].invoice.document_number == "INV-1"
    assert by_row[2].invoice.amount == 1200.5 and by_row[2].invoice.stage is Stage.R3
    assert (by_row[4].action, by_row[4].reason_code) == (Action.IGNORED, "DUPLICATE_ROW")
    assert by_row[5].reason_code == "INVALID_AMOUNT" and by_row[5].action is Action.FAILED
    assert by_row[6].reason_code == "NON_POSITIVE_AMOUNT"
    assert by_row[7].reason_code == "INVALID_DUE_DATE"
    assert by_row[8].invoice.stage is Stage.INITIAL and by_row[8].invoice.email_valid is False
    assert by_row[9].invoice.duplicate_conflict is True
    assert by_row[10].reason_code == "DUPLICATE_CONFLICT"
    assert by_row[11].reason_code == "NON_INVOICE"
    assert by_row[13].invoice.aging_days == 6 and by_row[13].invoice.stage is Stage.R1
    assert by_row[14].reason_code == "NOT_OVERDUE"
