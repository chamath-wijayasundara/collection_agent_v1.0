import sys

import pytest

pytest.importorskip("streamlit")


def test_launch_headless_and_forwards_args(monkeypatch):
    from streamlit.web import cli

    from collections_agent.ui import launch

    seen = {}
    monkeypatch.setattr(cli, "main", lambda: seen.setdefault("argv", list(sys.argv)) and 0)
    monkeypatch.setattr(sys, "argv", ["collections-ui", "--server.address", "0.0.0.0"])
    monkeypatch.setenv("COLLECTIONS_UI_PORT", "8600")
    with pytest.raises(SystemExit):
        launch.main()
    argv = seen["argv"]
    assert argv[:2] == ["streamlit", "run"] and argv[2].endswith("app.py")
    assert argv[argv.index("--server.port") + 1] == "8600"
    assert argv[argv.index("--server.headless") + 1] == "true"  # no first-run email prompt
    assert argv[-2:] == ["--server.address", "0.0.0.0"]
