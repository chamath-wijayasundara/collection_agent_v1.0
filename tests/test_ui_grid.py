import pytest

pytest.importorskip("st_aggrid")

from collections_agent.ui.grid import column_letter, grid_options, load_css  # noqa: E402
from collections_agent.ui.sheets import final_table, review_table  # noqa: E402

from .test_ui_sheets import RECORDS  # noqa: E402


def _leaf(opts, name):
    return next(c["children"][0] for c in opts["columnDefs"]
                if c.get("children") and c["children"][0]["field"] == name)


def _leaves(opts):
    return [c["children"][0] for c in opts["columnDefs"] if c.get("children")]


def test_letters_rownum_and_pinning():
    opts = grid_options(review_table(RECORDS))
    assert opts["columnDefs"][0]["headerName"] == "#" and opts["columnDefs"][0]["pinned"] == "left"
    assert [c["headerName"] for c in opts["columnDefs"][1:4]] == ["A", "B", "C"]
    assert _leaf(opts, "Document Number")["pinned"] == "left" and "pinned" not in _leaf(opts, "Stage")
    assert _leaf(opts, "_editable")["hide"] is True


def test_column_letter():
    assert [column_letter(n) for n in (1, 26, 27, 53)] == ["A", "Z", "AA", "BA"]


def test_decision_editable_only_when_requested():
    assert "cellEditor" not in _leaf(grid_options(review_table(RECORDS)), "Decision")
    d = _leaf(grid_options(review_table(RECORDS), editable_decision=True), "Decision")
    assert d["cellEditor"] == "agSelectCellEditor" and d["cellEditorParams"]["values"] == ["", "APPROVE", "HOLD"]
    assert "_editable" in str(d["editable"].js_code)


def test_defaults_and_amount_format():
    opts = grid_options(review_table(RECORDS))
    assert {k: opts["defaultColDef"][k] for k in ("filter", "sortable", "resizable", "editable")} == {
        "filter": True, "sortable": True, "resizable": True, "editable": False}
    amount = _leaf(opts, "Amount")
    assert "valueFormatter" in amount and amount["type"] == "rightAligned"
    assert opts["rowHeight"] == 20 and opts["headerHeight"] == 22


def test_status_colours():
    opts = grid_options(final_table(RECORDS))
    style = str(_leaf(opts, "Final Action")["cellStyle"].js_code)
    assert "#E2EFDA" in style and "#FFF2CC" in style and "#FCE4D6" in style and "#EDEDED" in style
    assert "#FFF2CC" in str(_leaf(opts, "Human Review Needed")["cellStyle"].js_code)


def test_no_html_renderers():
    for opts in (grid_options(final_table(RECORDS)), grid_options(review_table(RECORDS), editable_decision=True)):
        assert all("cellRenderer" not in c for c in _leaves(opts))


def test_css_has_excel_green():
    assert "#217346" in load_css()


def test_render_grid_keeps_edits_and_input_untouched(monkeypatch):
    import pandas as pd

    from collections_agent.ui import grid

    class Result:
        def __init__(self, data):
            self.data, self.selected_rows = data, None

    def fake_aggrid(data, **kw):  # like st_aggrid: tags the frame it is given, returns edited rows without the tag
        data["::auto_unique_id::"] = [str(i) for i in range(len(data))]
        edited = data.drop(columns=["::auto_unique_id::"]).copy()
        edited.loc[0, "Decision"] = "APPROVE"
        return Result(edited)

    monkeypatch.setattr(grid, "AgGrid", fake_aggrid)
    df = review_table(RECORDS)
    view = grid.render_grid(df, key="k", editable_decision=True)
    assert "::auto_unique_id::" not in df.columns
    assert list(view.data.columns) == list(df.columns)
    assert view.data.loc[0, "Decision"] == "APPROVE"


def test_render_grid_hides_grid_chrome(monkeypatch):
    from collections_agent.ui import grid

    seen = {}
    monkeypatch.setattr(grid, "AgGrid", lambda data, **kw: seen.update(kw))
    grid.render_grid(review_table(RECORDS), key="k")
    assert {k: seen[k] for k in ("show_search", "show_toolbar", "show_download_button", "enable_enterprise_modules")} == {
        "show_search": False, "show_toolbar": False, "show_download_button": False, "enable_enterprise_modules": False}
    assert seen["data_return_mode"] == "AS_INPUT"
