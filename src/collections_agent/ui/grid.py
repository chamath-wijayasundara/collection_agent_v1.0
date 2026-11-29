"""AG Grid (Community) set up to look and behave like an Excel sheet."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from st_aggrid import AgGrid, JsCode, StAggridTheme

from .sheets import DECISION_HEADER, DECISIONS, EDITABLE

FONT = 'Calibri, "Segoe UI", sans-serif'
DATE_COLUMNS = {"Due Date", "Promised Date"}
AMOUNT_COLUMNS = {"Amount"}
NUMBER_COLUMNS = {"Source Row", "Aging Days", "Days Overdue"}

_AMOUNT_FORMAT = JsCode("""function(p) {
  if (p.value === null || p.value === undefined || p.value === '') return '';
  const n = Number(p.value);
  return isNaN(n) ? String(p.value) : n.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});
}""")
_DATE_FORMAT = JsCode("""function(p) {
  if (!p.value) return '';
  return String(p.value).slice(0, 10);
}""")
_ACTION_STYLE = JsCode("""function(p) {
  const s = {SENT: ['#E2EFDA', '#375623'], DRAFTED: ['#FFF2CC', '#7F6000'],
             FAILED: ['#FCE4D6', '#C00000'], IGNORED: ['#EDEDED', '#595959']}[p.value];
  return s ? {backgroundColor: s[0], color: s[1], fontWeight: 600} : null;
}""")
_REVIEW_FLAG_STYLE = JsCode("""function(p) {
  return p.value === 'Yes' ? {backgroundColor: '#FFF2CC', color: '#7F6000', fontWeight: 600} : null;
}""")
_DECISION_STYLE = JsCode("""function(p) {
  if (p.data && p.data._editable === true)
    return {backgroundColor: '#FFFFFF', boxShadow: 'inset 0 0 0 1px #217346', fontWeight: 600};
  return {color: '#8A8886', backgroundColor: '#F3F2F1'};
}""")
_DECISION_EDITABLE = JsCode("function(p) { return p.data && p.data._editable === true; }")
_ROW_NUMBER = JsCode("function(p) { return p.node.rowIndex + 1; }")


def column_letter(n: int) -> str:
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def theme() -> StAggridTheme:
    return StAggridTheme(base="balham").withParams(
        fontFamily=FONT, fontSize=13, rowHeight=20, headerHeight=22, accentColor="#217346",
        headerBackgroundColor="#F3F2F1", headerTextColor="#201F1E", borderColor="#D4D4D4",
        rowBorder=True, columnBorder=True, wrapperBorderRadius=0, oddRowBackgroundColor="#FFFFFF",
        selectedRowBackgroundColor="#C6EFCE", cellHorizontalPadding=6, spacing=3,
    )


def _column(name: str, *, pinned: bool, editable_decision: bool) -> dict:
    col: dict = {"field": name, "headerName": name, "minWidth": 70}
    if name == EDITABLE:
        return {**col, "hide": True, "filter": False}
    if pinned:
        col["pinned"] = "left"
    if name in AMOUNT_COLUMNS:
        col.update(valueFormatter=_AMOUNT_FORMAT, type="rightAligned", filter="agNumberColumnFilter")
    elif name in NUMBER_COLUMNS:
        col.update(type="rightAligned", filter="agNumberColumnFilter", width=90)
    elif name in DATE_COLUMNS:
        col.update(valueFormatter=_DATE_FORMAT, width=110)
    if name == "Final Action":
        col["cellStyle"] = _ACTION_STYLE
    if name == "Human Review Needed":
        col["cellStyle"] = _REVIEW_FLAG_STYLE
    if name in {"Summary", "Reply Summary", "Review Reason", "Detail"}:
        col["width"] = 320
    if name == DECISION_HEADER and editable_decision:
        col.update(editable=_DECISION_EDITABLE, cellEditor="agSelectCellEditor",
                   cellEditorParams={"values": ["", *DECISIONS]}, cellStyle=_DECISION_STYLE,
                   singleClickEdit=True, width=110)
    return col


def grid_options(df: pd.DataFrame, *, editable_decision: bool = False, pinned: int = 2) -> dict:
    """gridOptions for an Excel-like sheet: row numbers, column letters, frozen first columns, filters."""
    row_number = {"headerName": "#", "valueGetter": _ROW_NUMBER, "pinned": "left", "width": 46, "maxWidth": 60,
                  "filter": False, "sortable": False, "resizable": False, "suppressMovable": True,
                  "cellStyle": {"backgroundColor": "#F3F2F1", "color": "#605E5C", "textAlign": "center"}}
    groups = []
    visible = 0
    for name in df.columns:
        if name == EDITABLE:
            groups.append({"headerName": "", "children": [_column(name, pinned=False, editable_decision=False)]})
            continue
        visible += 1
        leaf = _column(name, pinned=visible <= pinned, editable_decision=editable_decision)
        group = {"headerName": column_letter(visible), "children": [leaf], "headerClass": "xl-col-letter"}
        if visible <= pinned:
            group["pinned"] = "left"
        groups.append(group)
    return {
        "columnDefs": [row_number, *groups],
        "defaultColDef": {"filter": True, "sortable": True, "resizable": True, "editable": False,
                          "floatingFilter": False, "suppressHeaderMenuButton": False},
        "rowHeight": 20,
        "headerHeight": 22,
        "groupHeaderHeight": 18,
        "rowSelection": {"mode": "singleRow", "checkboxes": False, "enableClickSelection": True},
        "stopEditingWhenCellsLoseFocus": True,
        "enableCellTextSelection": True,
        "suppressDragLeaveHidesColumns": True,
    }


@dataclass
class GridView:
    data: pd.DataFrame
    selected: list[dict] = field(default_factory=list)


def render_grid(df: pd.DataFrame, key: str, *, editable_decision: bool = False, height: int = 520) -> GridView:
    # st_aggrid adds its "::auto_unique_id::" column to the frame it is given: hand it a copy.
    result = AgGrid(
        df.copy(), gridOptions=grid_options(df, editable_decision=editable_decision), key=key, height=height,
        theme=theme(), allow_unsafe_jscode=True, enable_enterprise_modules=False,
        update_on=["cellValueChanged", "selectionChanged"], show_toolbar=False, show_search=False,
        data_return_mode="AS_INPUT",  # every row comes back, so a filter can't drop edits
        show_download_button=False,
    )
    data = getattr(result, "data", None) if result is not None else None
    if not isinstance(data, pd.DataFrame) or not set(df.columns) <= set(data.columns) or len(data) != len(df):
        data = df
    else:
        data = data[list(df.columns)].reset_index(drop=True)
    selected = getattr(result, "selected_rows", None) if result is not None else None
    rows = selected.to_dict("records") if isinstance(selected, pd.DataFrame) else []
    return GridView(data=data, selected=rows)


def load_css() -> str:
    return (Path(__file__).with_name("excel.css")).read_text(encoding="utf-8")
