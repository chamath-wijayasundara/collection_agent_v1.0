"""Drift guard: the VBA macro (excel_macro/) must apply the same stage rules and subjects as the Python engine.

VBA cannot run here, so these tests read the .bas source and compare its tables with eligibility.py and composer.py.
"""
from __future__ import annotations

import re
from pathlib import Path

from collections_agent.composer import SUBJECTS
from collections_agent.eligibility import ESCALATION_AFTER, EXACT_STAGES

BAS = (Path(__file__).resolve().parents[1] / "excel_macro" / "modCollectionsEligibility.bas").read_text()


def _function(name: str) -> str:
    match = re.search(rf"Function {name}\(.*?End Function", BAS, re.S)
    assert match, f"{name} not found in the macro"
    return match.group(0)


def test_exact_stage_table_matches_python():
    cases = dict(re.findall(r'Case (\d+): AssignStage = "(\w+)"', _function("AssignStage")))
    assert {int(k): v for k, v in cases.items()} == {k: v.value for k, v in EXACT_STAGES.items()}


def test_escalation_threshold_matches_python():
    const = re.search(r"Const ESCALATION_AFTER As Long = (\d+)", BAS)
    assert const and int(const.group(1)) == ESCALATION_AFTER
    assert "If agingDays > ESCALATION_AFTER Then" in _function("AssignStage")


def test_subject_lines_match_composer():
    vba = dict(re.findall(r'Case "(\w+)": Subject = (.+)', _function("Subject")))
    for stage, template in SUBJECTS.items():
        expected = template.replace("{{ doc }}", "INV-1").replace("{{ aging }}", "12")
        expr = vba[stage.value].strip()
        rendered = "".join(
            part.strip().strip('"') if part.strip().startswith('"') else {"x.DocNo": "INV-1", "x.Aging": "12"}[part.strip()]
            for part in expr.split("&")
        )
        assert rendered == expected, stage


def test_macro_is_mac_safe_and_never_sends():
    code = "\n".join(line.split("'")[0] for line in BAS.splitlines())
    for windows_only in ("Scripting.Dictionary", "VBScript.RegExp", "Outlook.Application", ".Send"):
        assert windows_only not in code
