"""Reminder-stage rules (brief section 3). Exact matches only; every invoice gets at most one stage."""
from __future__ import annotations

from collections.abc import Iterable

from .models import Invoice, Stage

EXACT_STAGES = {4: Stage.INITIAL, 6: Stage.R1, 8: Stage.R2, 10: Stage.R3}
ESCALATION_AFTER = 10


def assign_stage(aging_days: int) -> Stage | None:
    """None means "outside the rules": aging 0 (not overdue) or between stages (1-3, 5, 7, 9)."""
    if aging_days > ESCALATION_AFTER:
        return Stage.ESCALATION
    return EXACT_STAGES.get(aging_days)


def split_by_stage(invoices: Iterable[Invoice]) -> dict[Stage, list[Invoice]]:
    lists: dict[Stage, list[Invoice]] = {stage: [] for stage in Stage}
    for invoice in invoices:
        if invoice.stage is not None:
            lists[invoice.stage].append(invoice)
    return lists
