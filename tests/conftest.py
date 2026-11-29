from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
DATASET = ROOT / "docs" / "Collection Email Automation Synthetic Data.xlsx"
INBOX = ROOT / "data" / "mock_inbox.json"


@pytest.fixture(scope="session")
def dataset() -> Path:
    return DATASET
