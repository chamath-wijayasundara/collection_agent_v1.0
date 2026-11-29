"""Read and validate the AR workbook (brief section 2).

Every non-blank data row ends in exactly one RowOutcome: either an Invoice that continues to staging,
or IGNORED/FAILED with a reason code. Nothing is dropped silently.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .eligibility import assign_stage
from .models import Action, Invoice

INVOICE_PREFIX = "INV-"
CREDIT_PREFIXES = ("CRD-", "CM-", "CRN-")
EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+'-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")

COLUMNS = {  # canonical field -> accepted header spellings (normalised)
    "customer_name": {"customer name", "customer", "name"},
    "customer_email": {"customer email", "email", "customer e mail"},
    "document_number": {"document number", "doc number", "document no", "invoice number"},
    "amount": {"invoice amount", "amount", "outstanding amount"},
    "issue_date": {"issue date", "invoice date"},
    "due_date": {"due date"},
    "aging_days": {"aging days", "ageing days", "days overdue"},
}
REQUIRED = ("customer_email", "document_number", "amount", "due_date")


@dataclass
class RowOutcome:
    source_row: int
    raw: dict[str, Any]
    document_number: str = ""
    customer_name: str | None = None
    customer_email: str | None = None
    amount: float | None = None
    due_date: date | None = None
    aging_days: int | None = None
    action: Action | None = None  # None -> continues as an invoice
    reason_code: str = ""
    reason: str = ""
    invoice: Invoice | None = None


@dataclass
class IngestResult:
    as_of: date
    rows: list[RowOutcome]
    warnings: list[str] = field(default_factory=list)

    @property
    def invoices(self) -> list[Invoice]:
        return [r.invoice for r in self.rows if r.invoice is not None and r.action is None]


def _norm_header(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(value or "").casefold()).strip()


def _blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def parse_amount(value: Any) -> float | None:
    if isinstance(value, bool) or _blank(value):
        return None
    if isinstance(value, (int, float)):
        return float(value) if value == value else None  # NaN check
    text = re.sub(r"[\s$€£,]|USD|EUR|GBP", "", str(value), flags=re.I)
    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()")
    try:
        number = float(text)
    except ValueError:
        return None
    return -number if negative else number


_DATE_FORMATS = ("%Y-%m-%d", "%d-%b-%Y", "%d %b %Y", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d", "%d.%m.%Y")


def parse_date(value: Any) -> date | None:
    if _blank(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool) and 20000 < value < 80000:
        return date(1899, 12, 30) + timedelta(days=int(value))  # Excel serial date
    text = str(value).strip()
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text).date()
    except ValueError:
        return None


def _parse_int(value: Any) -> int | None:
    if isinstance(value, bool) or _blank(value):
        return None
    if isinstance(value, (int, float)):
        return int(value) if float(value).is_integer() else None
    text = str(value).strip()
    return int(text) if re.fullmatch(r"-?\d+", text) else None


def _read_as_of(wb, warnings: list[str]) -> date | None:
    if "Controls" not in wb.sheetnames:
        return None
    for row in wb["Controls"].iter_rows(values_only=True):
        if row and _norm_header(row[0]) == "as of date" and len(row) > 1:
            parsed = parse_date(row[1])
            if parsed is None:
                warnings.append(f"Controls 'As Of Date' value {row[1]!r} is not a date")
            return parsed
    return None


def _find_sheet(wb) -> str:
    if "AR_Data" in wb.sheetnames:
        return "AR_Data"
    for name in wb.sheetnames:
        first = next(wb[name].iter_rows(max_row=1, values_only=True), ())
        if {_norm_header(v) for v in first} & COLUMNS["document_number"]:
            return name
    raise ValueError("No sheet with a 'Document Number' column was found")


def load_ar(path: Path | str, as_of: date | None = None) -> IngestResult:
    path = Path(path)
    warnings: list[str] = []
    values_wb = load_workbook(path, data_only=True, read_only=True)
    formulas_wb = load_workbook(path, data_only=False, read_only=True)
    try:
        sheet = _find_sheet(values_wb)
        workbook_as_of = _read_as_of(values_wb, warnings)
        if as_of is None:
            as_of = workbook_as_of
        elif workbook_as_of and workbook_as_of != as_of:
            warnings.append(f"As-of date overridden: workbook says {workbook_as_of}, run uses {as_of}")
        if as_of is None:
            as_of = date.today()
            warnings.append(f"No As Of Date in Controls; using today's date {as_of}")

        value_rows = list(values_wb[sheet].iter_rows(values_only=True))
        formula_rows = list(formulas_wb[sheet].iter_rows(values_only=True))
    finally:
        values_wb.close()
        formulas_wb.close()

    if not value_rows:
        raise ValueError(f"Sheet {sheet!r} is empty")
    header = [_norm_header(h) for h in value_rows[0]]
    index: dict[str, int] = {}
    for fieldname, spellings in COLUMNS.items():
        for i, h in enumerate(header):
            if h in spellings:
                index[fieldname] = i
                break
    missing = [c for c in REQUIRED if c not in index]
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}")

    aging_col = index.get("aging_days")
    if aging_col is not None and any(
        isinstance(r[aging_col], str) and r[aging_col].startswith("=") for r in formula_rows[1:] if len(r) > aging_col
    ):
        warnings.append("Aging Days is formula-driven (As Of Date - Due Date); it is recomputed and cross-checked")

    rows: list[RowOutcome] = []
    for number, values in enumerate(value_rows[1:], start=2):
        if all(_blank(v) for v in values):
            continue
        raw = {f: (values[i] if i < len(values) else None) for f, i in index.items()}
        rows.append(_validate(number, raw, as_of, warnings))

    _mark_duplicates(rows)
    _attach_credits(rows)
    _stage(rows)
    return IngestResult(as_of=as_of, rows=rows, warnings=warnings)


def _validate(number: int, raw: dict[str, Any], as_of: date, warnings: list[str]) -> RowOutcome:
    out = RowOutcome(source_row=number, raw=raw)
    out.document_number = str(raw.get("document_number") or "").strip().upper()
    name = raw.get("customer_name")
    out.customer_name = str(name).strip() if not _blank(name) else None
    email = raw.get("customer_email")
    out.customer_email = str(email).strip().lower() if not _blank(email) else None
    out.amount = parse_amount(raw.get("amount"))
    out.due_date = parse_date(raw.get("due_date"))

    def fail(code: str, reason: str) -> RowOutcome:
        out.action, out.reason_code, out.reason = Action.FAILED, code, reason
        return out

    if not out.document_number:
        return fail("MISSING_DOC_NUMBER", "Document Number is blank")
    if not out.document_number.startswith(INVOICE_PREFIX):
        out.action, out.reason_code = Action.IGNORED, "NON_INVOICE"
        out.reason = f"Document type '{out.document_number.split('-')[0]}' is not an invoice"
        return out
    if out.amount is None:
        return fail("INVALID_AMOUNT", f"Invoice Amount {raw.get('amount')!r} is not a number")
    if out.amount <= 0:
        return fail("NON_POSITIVE_AMOUNT", f"Invoice Amount {out.amount} is not positive")

    cached = _parse_int(raw.get("aging_days"))
    if out.due_date is not None:
        computed = max((as_of - out.due_date).days, 0)
        if cached is not None and cached != computed:
            warnings.append(f"Row {number} {out.document_number}: cached Aging Days {cached} != recomputed {computed}; using {computed}")
        out.aging_days = computed
    elif cached is not None and cached >= 0:
        out.aging_days = cached
        warnings.append(f"Row {number} {out.document_number}: Due Date missing or invalid; using cached Aging Days {cached}")
    else:
        return fail("INVALID_DUE_DATE", f"Due Date {raw.get('due_date')!r} is missing or invalid and no aging value exists")

    issue = parse_date(raw.get("issue_date"))
    if issue and out.due_date and issue > out.due_date:
        warnings.append(f"Row {number} {out.document_number}: Issue Date {issue} is after Due Date {out.due_date}")

    email_ok = bool(out.customer_email and EMAIL_RE.match(out.customer_email))
    out.invoice = Invoice(
        source_row=number,
        customer_name=out.customer_name,
        customer_email=out.customer_email,
        document_number=out.document_number,
        amount=round(out.amount, 2),
        issue_date=issue,
        due_date=out.due_date or (as_of - timedelta(days=out.aging_days)),
        aging_days=out.aging_days,
        email_valid=email_ok,
    )
    return out


def _signature(r: RowOutcome) -> tuple:
    return (r.customer_email, r.amount, r.due_date)


def _mark_duplicates(rows: list[RowOutcome]) -> None:
    """Keep the first row per invoice number. Identical repeats are ignored; conflicting repeats fail and
    flag the kept row for review, because we cannot tell which version is right."""
    first: dict[str, RowOutcome] = {}
    for r in rows:
        if r.invoice is None or r.action is not None:
            continue
        kept = first.get(r.document_number)
        if kept is None:
            first[r.document_number] = r
        elif _signature(kept) == _signature(r):
            r.action, r.reason_code = Action.IGNORED, "DUPLICATE_ROW"
            r.reason = f"Exact duplicate of row {kept.source_row}"
        else:
            r.action, r.reason_code = Action.FAILED, "DUPLICATE_CONFLICT"
            r.reason = f"Same Document Number as row {kept.source_row} with different values"
            assert kept.invoice is not None
            kept.invoice.duplicate_conflict = True


def _attach_credits(rows: list[RowOutcome]) -> None:
    """Credit memos are not eligible, but an open credit for the same customer is review context."""
    credits: dict[str, list[RowOutcome]] = {}
    for r in rows:
        if r.reason_code == "NON_INVOICE" and r.document_number.startswith(CREDIT_PREFIXES) and r.customer_email:
            credits.setdefault(r.customer_email, []).append(r)
    for r in rows:
        if r.invoice is not None and r.customer_email in credits:
            memos = credits[r.customer_email]
            r.invoice.open_credits = [m.document_number for m in memos]
            r.invoice.open_credit_amount = round(sum(abs(m.amount or 0) for m in memos), 2)


def _stage(rows: list[RowOutcome]) -> None:
    for r in rows:
        if r.invoice is None or r.action is not None:
            continue
        if r.invoice.aging_days == 0:
            r.action, r.reason_code, r.reason = Action.IGNORED, "NOT_OVERDUE", "Aging Days is 0"
            continue
        stage = assign_stage(r.invoice.aging_days)
        if stage is None:
            r.action, r.reason_code = Action.IGNORED, "BETWEEN_STAGES"
            r.reason = f"Aging {r.invoice.aging_days} days matches no reminder rule (4/6/8/10/>10)"
            continue
        r.invoice.stage = stage
