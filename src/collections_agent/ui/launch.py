"""`collections-ui`: starts the Streamlit app (port COLLECTIONS_UI_PORT, default 8501)."""
from __future__ import annotations

import os
import sys
from pathlib import Path


def main() -> None:
    from streamlit.web import cli

    app = Path(__file__).with_name("app.py")
    extra = sys.argv[1:]
    sys.argv = ["streamlit", "run", str(app), "--server.port", os.getenv("COLLECTIONS_UI_PORT", "8501"),
                "--theme.primaryColor", "#217346", "--theme.base", "light", "--client.toolbarMode", "minimal",
                "--browser.gatherUsageStats", "false",
                # headless: no interactive first-run email prompt; Streamlit still prints the local URL
                "--server.headless", "true", *extra]
    sys.exit(cli.main())
