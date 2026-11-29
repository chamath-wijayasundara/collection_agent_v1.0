# Streamlit UI Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** An Excel-look Streamlit app that runs collections, shows the result sheets and handles review and release, using only the existing FastAPI service.

**Architecture:** `src/collections_agent/ui/` holds a thin HTTP client (`client.py`), pure table shaping ported from the add-in's `rows.ts` (`sheets.py`), AG Grid option builders (`grid.py`) and the Streamlit page (`app.py` + `excel.css`). The API gains persisted per-run status and `GET /runs`. No business logic in the UI.

**Tech Stack:** Python 3.11, Streamlit ≥ 1.50 (1.67 current), streamlit-aggrid ≥ 1.2 (AG Grid Community), httpx, pandas, pytest, `streamlit.testing.v1.AppTest`.

**Spec:** `docs/superpowers/specs/2026-11-29-streamlit-ui-design.md`

## Global Constraints

- The UI reaches the engine **only over HTTP**. Base URL `COLLECTIONS_API_URL`, default `http://127.0.0.1:8000`. No imports from `pipeline`, `policy`, `review` or `ingest` in `ui/`.
- Sheet names and column orders are exactly those in `excel_addin/src/rows.ts`. Values are **not** passed through `safeText` (no leading apostrophe).
- Untrusted text (customer email, model output, API error text) is never rendered with `unsafe_allow_html=True`. The only HTML or CSS injected is the static `excel.css`.
- AG Grid Community only: `enable_enterprise_modules=False`. JsCode is used only for our own static snippets (`allow_unsafe_jscode=True` is fine on that basis).
- Excel green is `#217346`. Font is `Calibri, "Segoe UI", sans-serif` at 11px, row height 20px. Amount uses `#,##0.00`, dates `YYYY-MM-DD`.
- Final Action colours: SENT green, DRAFTED amber, FAILED red, IGNORED grey. "Human Review Needed = Yes" is amber.
- TEST_MODE stays on (the API enforces it). Do not change the existing endpoints' behaviour: the Excel add-in must keep working unchanged.
- The UI dependencies are an optional extra, `ui`. UI tests skip cleanly (`pytest.importorskip`) when the extra isn't installed.
- Every commit message ends with `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. Work on branch `feature/streamlit-ui`.

## Review Focus

1. **The API goes down after a run has loaded.** Expected: a banner and "API not reachable" in the status bar, the last loaded sheets still visible, Run and Release disabled. Covered by a test in Task 5: `test_api_down_keeps_last_run`.
2. **`?run=` with an unknown or malformed id.** Expected: a "Run not found" banner, the app still usable, the query parameter cleared. Covered in Task 5: `test_unknown_run_param`.
3. **Release with no changed decisions, or with no reviewer name.** Expected: an error message and no POST sent. Covered in Task 3 (`test_changed_decisions_*`) and Task 5 (`test_release_guards`).
4. **An upload that isn't .xlsx, or a workbook with no `AR_Data` sheet.** Expected: a clear error for the first, a first-sheet preview for the second, and no crash. Covered in Task 3: `test_ar_preview_*`.
5. **Records with `amount: None` or with HTML in the reply summary.** Expected: a blank cell (never `nan`), Sum ignoring the missing amounts, and the HTML shown as literal text. Covered in Task 3 (`test_amount_stats_skips_none`) and Task 4 (`test_no_html_renderers`).

---

### Task 1: API: persisted run status and `GET /runs`

**Files:**
- Modify: `src/collections_agent/api.py` (`create_run`, `_execute`, `get_run`; new `list_runs`; docstring)
- Test: `tests/test_api_and_review.py`

**Interfaces:**
- Produces: `GET /runs?limit=20` returns `{"runs": [{"run_id", "status", "as_of_date", "analyzer", "started_at", "action_sent", "action_drafted", "action_failed", "error"?}]}`, newest `started_at` first. `limit` is clamped to 1..100. The counts are `null` until the run is done.
- Produces: `<runs>/<run_id>/status.json` holding `{"status": "running"|"done"|"failed", "analyzer": str, "as_of": "YYYY-MM-DD"|null, "started_at": "<UTC ISO, seconds>", "error"?: str}`.
- `GET /runs/{id}` checks, in order: in-memory `_status`, then `status.json`, then `run.json` (meaning done). Otherwise it returns 404, as today.

- [ ] **Step 1: Write the failing tests**

```python
def test_list_runs(client):
    run_id = _start(client)
    _wait(client, run_id)
    runs = client.get("/runs").json()["runs"]
    row = next(r for r in runs if r["run_id"] == run_id)
    assert row["status"] == "done" and row["analyzer"] == "rules"
    assert row["action_drafted"] == 29 and row["action_sent"] == 187
    assert row["as_of_date"] == "2026-03-25" and row["started_at"]

def test_status_survives_restart(client, tmp_path):
    from collections_agent import api
    failed = tmp_path / "api" / "runs" / "20261129-deadbeef"
    failed.mkdir(parents=True)
    (failed / "status.json").write_text('{"status":"failed","analyzer":"llm","as_of":null,'
                                        '"started_at":"2026-11-29T10:00:00+00:00","error":"boom"}')
    api._status.clear()
    body = client.get("/runs/20261129-deadbeef").json()
    assert body["status"] == "failed" and body["error"] == "boom"
    assert any(r["run_id"] == "20261129-deadbeef" and r["status"] == "failed"
               for r in client.get("/runs").json()["runs"])

def test_list_runs_legacy_and_limit(client, tmp_path):
    run_id = _start(client)
    _wait(client, run_id)
    (tmp_path / "api" / "runs" / run_id / "status.json").unlink()  # a run from before this change
    row = next(r for r in client.get("/runs").json()["runs"] if r["run_id"] == run_id)
    assert row["status"] == "done" and row["started_at"]  # taken from the run.json file time
    assert len(client.get("/runs?limit=0").json()["runs"]) == 1  # clamped to 1
```

- [ ] **Step 2: Run them to check they fail**

Run: `uv run pytest tests/test_api_and_review.py -k "list_runs or restart" -v`
Expected: FAIL (405 or 404 on `GET /runs`, and a 404 for the failed run).

- [ ] **Step 3: Implement it in `api.py`**

Add the helpers `_write_status(out: Path, **fields) -> None` (merges into `status.json`; write to a temp file then `replace`) and `_read_status(out: Path) -> dict | None`. `create_run` writes `status.json` before starting the thread. `_execute` writes done or failed (the error is already cut to 500 characters). In `list_runs(limit: int = 20)`, scan `settings().output_dir` for directories matching `RUN_ID`. For each one, merge `status.json`, `_status` and the `run.json` summary (`as_of_date`, `analyzer`, the `action_*` counts). `started_at` falls back to the `run.json` mtime as UTC ISO. Sort newest first. Declare the `/runs` GET route before `/runs/{run_id}` for readability. Add `GET /runs` to the module docstring.

- [ ] **Step 4: Run the whole API suite**

Run: `uv run pytest tests/test_api_and_review.py -v`
Expected: all tests pass, old and new.

- [ ] **Step 5: Commit**

`git add src/collections_agent/api.py tests/test_api_and_review.py && git commit -m "feat(api): persist run status and add GET /runs"`

---

### Task 2: UI extra and HTTP client

**Files:**
- Modify: `pyproject.toml` (`[project.optional-dependencies] ui = ["streamlit>=1.50", "streamlit-aggrid>=1.2", "httpx>=0.28"]`; add `collections-ui = "collections_agent.ui.launch:main"` to `[project.scripts]`)
- Create: `src/collections_agent/ui/__init__.py` (empty), `src/collections_agent/ui/client.py`
- Test: `tests/test_ui_client.py`

**Interfaces:**
- Produces, in `client.py`:
  - `class ApiError(Exception)` with `.status: int` and `.message: str` (`str(e) == message`).
  - `class CollectionsClient`, constructed as `(base_url: str | None = None, *, transport: httpx.BaseTransport | None = None, timeout_s: float = 30.0)`. `base_url` defaults to `os.getenv("COLLECTIONS_API_URL", "http://127.0.0.1:8000")`, with any trailing `/` removed. Exposes `.base_url`. Its methods:
    - `health() -> dict` (4 s timeout)
    - `start_run(workbook: bytes, filename: str, analyzer: str, as_of: date | None = None) -> dict` (300 s timeout; multipart `file`, `analyzer`, `as_of` only when set)
    - `get_run(run_id: str) -> dict`
    - `wait_for_run(run_id: str, on_tick: Callable[[dict], None] | None = None, interval_s: float = 1.5, max_s: float = 900, sleep: Callable[[float], None] = time.sleep) -> dict`
    - `get_draft(run_id: str, doc: str) -> dict`
    - `release(run_id: str, reviewer: str, decisions: dict[str, str]) -> dict`
    - `list_runs(limit: int = 20) -> list[dict]` (unwraps `["runs"]`)
    - `download(run_id: str, name: str) -> bytes`
  - Path segments go through `urllib.parse.quote(..., safe="")`.
- Error text, matching `excel_addin/src/api.ts`:
  - A non-2xx response becomes `ApiError(status, detail)` when `detail` is a string, otherwise `ApiError(status, f"HTTP {status}")`.
  - `httpx.TimeoutException` becomes `ApiError(0, f"Request timed out after {t:g} s")`.
  - Any other `httpx.HTTPError` becomes `ApiError(0, f"Cannot reach the Collections API ({exc})")`.
  - `wait_for_run` past `max_s` raises `ApiError(0, "The run is taking too long; check the API logs.")`.

- [ ] **Step 1: Install the extra and write the failing tests**

Run: `uv sync --extra ui`. Then write tests that build `CollectionsClient("http://api", transport=httpx.MockTransport(handler))`:

```python
pytest.importorskip("httpx")

def test_error_detail_mapped():  # 422 {"detail": "reviewer is required"}
    with pytest.raises(ApiError) as e: client.release("r1", "x", {})
    assert e.value.status == 422 and str(e.value) == "reviewer is required"

def test_non_string_detail():    # 422 {"detail": [{...}]}  -> "HTTP 422"
def test_unreachable():          # handler raises httpx.ConnectError("refused") -> status 0, startswith "Cannot reach the Collections API"
def test_timeout():              # handler raises httpx.ReadTimeout("t") -> "Request timed out after 30 s"
def test_start_run_multipart():  # asserts POST /runs, b'name="analyzer"' and b"rules" in body, no as_of part when None
def test_wait_for_run_polls():   # responses running, running, done -> returns done; on_tick called 3x; sleep called 2x with 1.5
def test_wait_for_run_times_out(): # always running, max_s=0 -> ApiError "The run is taking too long; check the API logs."
def test_list_runs_unwraps():    # {"runs": [{"run_id": "a"}]} -> [{"run_id": "a"}], query limit=5
def test_path_quoting():         # get_draft("r1", "INV/../x") requests path /runs/r1/drafts/INV%2F..%2Fx
```

- [ ] **Step 2: Run them to check they fail**

Run: `uv run pytest tests/test_ui_client.py -v`
Expected: FAIL (ImportError: `collections_agent.ui.client`).

- [ ] **Step 3: Implement `client.py`**

One `_request(method, path, *, timeout_s=None, **kw) -> httpx.Response` handles the error mapping. Use a fresh `httpx.Client(base_url=..., transport=...)` per call, or one held on the instance. Either is fine.

- [ ] **Step 4: Run the tests to check they pass**

Run: `uv run pytest tests/test_ui_client.py -v`
Expected: PASS.

- [ ] **Step 5: Commit**

`git add pyproject.toml uv.lock src/collections_agent/ui tests/test_ui_client.py && git commit -m "feat(ui): add ui extra and HTTP client for the API"`

(`launch.py` comes in Task 5. The script entry only resolves once that file exists, which is fine between tasks.)

---

### Task 3: Sheet shaping (port of `rows.ts`)

**Files:**
- Create: `src/collections_agent/ui/sheets.py`
- Test: `tests/test_ui_sheets.py`

**Interfaces:**
- Produces these constants, copied verbatim from `rows.ts` and `main.ts`: `STAGE_SHEETS: list[tuple[str, str]]` (`("INITIAL", "CA Initial")` … `("ESCALATION", "CA Escalation")`), `FINAL_SHEET = "CA Final Actions"`, `REVIEW_SHEET = "CA Review"`, `DECISION_HEADER = "Decision"`, `DECISIONS = ("APPROVE", "HOLD")`, `SUMMARY_LABELS: list[tuple[str, str]]` (the 12 pairs from `main.ts`).
- Produces these functions:
  - `stage_table(records: list[dict], stage: str) -> pd.DataFrame`
  - `final_table(records) -> pd.DataFrame`
  - `review_table(records) -> pd.DataFrame`: the `reviewTable` columns plus a trailing hidden bool column `EDITABLE = "_editable"`, which is True when `final_action == "DRAFTED"`. The Decision value is blank for rows awaiting review and the stored decision otherwise. The Status text matches `rows.ts` exactly.
  - `awaiting_count(records) -> int`: rows that are DRAFTED and whose `review_decision != "HOLD"`.
  - `fill_awaiting(df: pd.DataFrame, decision: str) -> pd.DataFrame`: sets Decision only where `_editable` is True and Decision is blank.
  - `changed_decisions(original: pd.DataFrame, edited: pd.DataFrame) -> tuple[dict[str, str], list[str]]`: only editable rows whose Decision changed and is not blank. Values are trimmed and upper-cased. Values outside `DECISIONS` go in `invalid` as `f'{doc}: "{raw}"'`.
  - `amount_stats(rows: list[dict]) -> tuple[float, int]`: the sum and count of the non-null `Amount` values.
  - `read_ar_preview(data: bytes) -> tuple[str, pd.DataFrame]`: uses the sheet named `AR_Data` (case-insensitive), else the first sheet. Raises `ValueError("upload an .xlsx workbook")` when the data doesn't start with `b"PK"` or openpyxl can't read it.
- Missing values come out as `""` in text columns and `None` in numeric columns (never `NaN` or `"None"`). Numbers stay numeric.

- [ ] **Step 1: Write the failing tests**

Use a small `RECORDS` fixture (one row per stage; one DRAFTED with no decision; one DRAFTED with `review_decision="HOLD", reviewed_by="Ann"`; one SENT with `review_decision="APPROVE", reviewed_by="Ann"`; one IGNORED with `amount=None`).

```python
def test_stage_table_columns():
    df = stage_table(RECORDS, "R1")
    assert list(df.columns) == ["Source Row", "Customer Name", "Customer Email", "Document Number", "Amount", "Due Date", "Aging Days", "Final Action"]
    assert set(df["Document Number"]) == {"INV-R1"}

def test_final_table_columns():  # 13 headers exactly as rows.ts finalTable; one row per record
def test_review_table_status_and_editable():
    df = review_table(RECORDS).set_index("Document Number")
    assert df.loc["INV-DRAFT", "Status"] == "Awaiting review" and df.loc["INV-DRAFT", "Decision"] == ""
    assert df.loc["INV-HELD", "Status"] == "Held by Ann" and df.loc["INV-HELD", "Decision"] == "HOLD"
    assert df.loc["INV-SENT", "Status"] == "SENT (released by Ann)"
    assert df["_editable"].to_dict() == {"INV-DRAFT": True, "INV-HELD": True, "INV-SENT": False}
    assert df.loc["INV-DRAFT", "Classification"] == "No reply"  # fixture: classification None

def test_awaiting_count():  # == 1 (held row excluded)
def test_fill_awaiting_only_blank_editable():  # INV-DRAFT -> APPROVE, INV-HELD stays HOLD, INV-SENT unchanged
def test_changed_decisions_only_changes():
    orig = review_table(RECORDS); ed = orig.copy()
    ed.loc[ed["Document Number"] == "INV-HELD", "Decision"] = "approve"
    assert changed_decisions(orig, ed) == ({"INV-HELD": "APPROVE"}, [])
def test_changed_decisions_invalid_and_locked():  # "maybe" -> invalid ['INV-DRAFT: "MAYBE"']; edit on INV-SENT ignored
def test_changed_decisions_none():  # unchanged -> ({}, [])
def test_amount_stats_skips_none():  # [{"Amount": 10.5}, {"Amount": None}, {"Amount": 4}] -> (14.5, 2)
def test_ar_preview_named_sheet(dataset):  # read_ar_preview(dataset.read_bytes())[0] == "AR_Data", 300 rows
def test_ar_preview_first_sheet_fallback(tmp_path):  # workbook with only "Sheet1" -> ("Sheet1", df)
def test_ar_preview_rejects_non_xlsx():  # b"nope" and b"PK\x03\x04junk" -> ValueError("upload an .xlsx workbook")
```

- [ ] **Step 2: Run them to check they fail**

Run: `uv run pytest tests/test_ui_sheets.py -v`
Expected: FAIL (ImportError).

- [ ] **Step 3: Implement `sheets.py`**

Build each table from a list of row lists with explicit column lists, as in `rows.ts`. Then use `df.astype(object).where(df.notna(), None)` for numeric columns, and fill the text columns with `""`.

- [ ] **Step 4: Run the tests to check they pass**

Run: `uv run pytest tests/test_ui_sheets.py -v`
Expected: PASS.

- [ ] **Step 5: Commit**

`git add src/collections_agent/ui/sheets.py tests/test_ui_sheets.py && git commit -m "feat(ui): sheet shaping mirroring the Excel add-in"`

---

### Task 4: Excel-style grid and theme

**Files:**
- Create: `src/collections_agent/ui/grid.py`, `src/collections_agent/ui/excel.css`, `.streamlit/config.toml`
- Test: `tests/test_ui_grid.py`

**Interfaces:**
- Consumes: `sheets.EDITABLE`, `sheets.DECISION_HEADER`, `sheets.DECISIONS`.
- Produces:
  - `grid_options(df: pd.DataFrame, *, editable_decision: bool = False, pinned: int = 2) -> dict`: plain AG Grid `gridOptions` (JsCode objects allowed as values).
  - `render_grid(df: pd.DataFrame, key: str, *, editable_decision: bool = False, height: int = 520) -> GridView`.
  - `@dataclass GridView: data: pd.DataFrame; selected: list[dict]`.
  - `load_css() -> str`: the contents of `excel.css`.
- What `grid_options` must produce:
  - A pinned-left row-number column `"#"` (valueGetter `node.rowIndex + 1`, grey, width 46, no filter).
  - Every data column wrapped in a column group whose `headerName` is its Excel letter (A, B, …; use `columnLetter` logic ported as `column_letter(n: int) -> str`).
  - The first `pinned` data columns get `pinned: "left"`.
  - `defaultColDef = {"filter": True, "sortable": True, "resizable": True, "editable": False}`.
  - `rowHeight = 20`, `headerHeight = 22`, `rowSelection` single (use the form the installed streamlit-aggrid accepts).
  - `_editable` is `hide: True`.
  - Amount gets a `valueFormatter` that gives `#,##0.00` (`toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2})`, blank for null) and `type: "rightAligned"`.
  - "Final Action" and "Human Review Needed" get a `cellStyle` JsCode using the Global Constraints colours (SENT `#E2EFDA`/`#375623`, DRAFTED `#FFF2CC`/`#7F6000`, FAILED `#FCE4D6`/`#C00000`, IGNORED `#EDEDED`/`#595959`; Yes = DRAFTED colours).
  - With `editable_decision=True`, Decision gets `editable: JsCode("p => p.data._editable === true")`, `cellEditor: "agSelectCellEditor"`, `cellEditorParams.values = ["", "APPROVE", "HOLD"]`, a white background with a green border on editable rows, and grey text on locked ones.
  - No column has a `cellRenderer`.
- `render_grid` calls `AgGrid(df, gridOptions=..., key=key, height=height, theme="balham", allow_unsafe_jscode=True, enable_enterprise_modules=False, update_on=["cellValueChanged", "selectionChanged"], fit_columns_on_grid_load=False)`. It returns the edited data, or the original `df` when the component returns None (for example under AppTest), plus the selected rows as dicts.

- [ ] **Step 1: Write the failing tests**

```python
pytest.importorskip("st_aggrid")

def _leaf(opts, name): return next(c["children"][0] for c in opts["columnDefs"] if c.get("children") and c["children"][0]["field"] == name)

def test_letters_rownum_and_pinning():
    opts = grid_options(review_table(RECORDS))
    assert opts["columnDefs"][0]["headerName"] == "#" and opts["columnDefs"][0]["pinned"] == "left"
    assert [c["headerName"] for c in opts["columnDefs"][1:4]] == ["A", "B", "C"]
    assert _leaf(opts, "Document Number")["pinned"] == "left" and "pinned" not in _leaf(opts, "Stage")
    assert _leaf(opts, "_editable")["hide"] is True

def test_column_letter():  # 1 -> "A", 26 -> "Z", 27 -> "AA", 53 -> "BA"
def test_decision_editable_only_when_requested():
    assert "cellEditor" not in _leaf(grid_options(review_table(RECORDS)), "Decision")
    d = _leaf(grid_options(review_table(RECORDS), editable_decision=True), "Decision")
    assert d["cellEditor"] == "agSelectCellEditor" and d["cellEditorParams"]["values"] == ["", "APPROVE", "HOLD"]
    assert "_editable" in str(d["editable"].js_code)
def test_defaults_and_amount_format():  # defaultColDef filter/sortable/resizable True; Amount has valueFormatter & rightAligned
def test_no_html_renderers():  # no leaf column has "cellRenderer"
def test_css_has_excel_green():  # "#217346" in load_css()
```

- [ ] **Step 2: Run them to check they fail**

Run: `uv run pytest tests/test_ui_grid.py -v`
Expected: FAIL (ImportError).

- [ ] **Step 3: Implement `grid.py`, `excel.css` and `.streamlit/config.toml`**

`config.toml`:

```toml
[theme]
base = "light"
primaryColor = "#217346"
backgroundColor = "#FFFFFF"
secondaryBackgroundColor = "#F3F2F1"
textColor = "#201F1E"
font = "sans serif"

[client]
toolbarMode = "minimal"
showSidebarNavigation = false

[browser]
gatherUsageStats = false
```

`excel.css` styles:
- the title bar (`.xl-title`, green `#217346`, white text)
- the ribbon (`st.tabs` tab list: green underline on the active tab; groups are `.xl-group` with a 1px `#D1D1D1` border and a caption under the group)
- the formula bar (`.xl-fx`: name box 140px plus an `fx` label and the text)
- the sheet-tab strip (target the radio or segmented control under a `.xl-sheets` marker: flat tabs, active tab white with a green bottom border, the rest `#F3F2F1`)
- the status bar (`.xl-status`: `#F3F2F1`, 12px, Sum/Count right-aligned)
- hiding the Streamlit header padding and the default main-menu chrome
- the AG Grid Balham overrides: font, gridlines `#D4D4D4`, header `#F3F2F1`

Markers are static `st.markdown('<div class="xl-…">', unsafe_allow_html=True)` wrappers or `st.container(key="xl-…")` (the `.st-key-xl-…` class). Prefer the keyed containers.

- [ ] **Step 4: Run the tests to check they pass**

Run: `uv run pytest tests/test_ui_grid.py -v`
Expected: PASS.

- [ ] **Step 5: Commit**

`git add src/collections_agent/ui/grid.py src/collections_agent/ui/excel.css .streamlit/config.toml tests/test_ui_grid.py && git commit -m "feat(ui): Excel-style AG Grid options and theme"`

---

### Task 5: The Streamlit app, launcher and README

**Files:**
- Create: `src/collections_agent/ui/app.py`, `src/collections_agent/ui/launch.py`
- Modify: `README.md` (new "Streamlit UI" section after "Excel add-in and API"; the test count line)
- Test: `tests/test_ui_app.py`

**Interfaces:**
- Consumes: `CollectionsClient` / `ApiError` (Task 2), everything in `sheets` (Task 3), `render_grid`, `GridView` and `load_css` (Task 4), `GET /runs` (Task 1).
- Produces:
  - `app.py` runs top to bottom as a Streamlit script. The client comes from `st.session_state.setdefault("client", CollectionsClient())`, so tests inject a fake.
  - Session keys: `client`, `run_id`, `run` (the last `get_run` body), `upload` (`{"name", "bytes"}`), `reviewer`, `review_original` (a DataFrame), `sheet` (the active tab label), `banner` (`(kind, text)`).
  - The query parameter is `run`.
  - `launch.main()` runs `streamlit.web.cli.main` with `sys.argv = ["streamlit", "run", <path of app.py>, "--server.port", os.getenv("COLLECTIONS_UI_PORT", "8501")]`.

Layout and behaviour, all as in the spec's "Screen layout", "Sheets" and "Flows":

- **Page setup.** `st.set_page_config(page_title="Collections Agent", layout="wide", initial_sidebar_state="collapsed")`, then inject `load_css()`.
- **Title bar.** It shows the file name: the upload name, or `results_<run_id>.xlsx`, or "Book1". It also shows a "TEST MODE" pill.
- **Ribbon.** `st.tabs(["File", "Home", "Review"])`, in that order:
  - *File:* Open recent (a selectbox from `list_runs()`, labelled `"{run_id} · {as_of_date} · {status} · sent {n} / drafts {m}"`, plus an Open button), New (clears the session except `client`), and API URL (a text input that rebuilds the client, plus a "Check connection" button).
  - *Home:* Workbook (`st.file_uploader` for xlsx), Run (analyzer select `auto/llm/agent/rules`, an optional as-of `st.date_input` with `value=None`, and **Run Collections**), Export (`st.download_button` for results.xlsx, final_actions.csv, responses.csv and audit.jsonl; each fetches through `client.download` on click, and is disabled until a run is done).
  - *Review:* Reviewer name, "Set awaiting → APPROVE" / "→ HOLD", **Release decisions**.
- **Run.** `start_run`, then `wait_for_run` with an `st.status` showing `"Processing (stages, replies, decisions)… {s} s"`. Store the run and set the query parameter. Make the active sheet CA Review when `action_drafted > 0`, otherwise Summary. A failed run sets `banner = ("error", error)`.
- **Release.** The checks run in this order: no run → "Run collections first."; blank reviewer → "Enter your name: releases are recorded against the reviewer."; invalid values → "Fix these decisions (APPROVE or HOLD only): …"; nothing changed → "Set APPROVE or HOLD in the Decision column of CA Review first.". Each of these sets the banner and makes no POST. Otherwise an `@st.dialog("Release decisions")` shows `"Release {a}, hold {h}?"` with Confirm. Confirm calls `release`, re-fetches the run, and sets the banner to `"Released {sent}, held {held}."`, plus `" Not applied: DOC (error); …"` when there are errors.
- **Formula bar.** It shows the selected row's Document Number and its longest text value. When nothing is selected it shows the first column header and an empty value.
- **Sheet area.**
  - Summary: KPI tiles via `st.metric` in rows of 4 using `SUMMARY_LABELS`, and a bar chart (`st.bar_chart`) of `stage_*` counts.
  - AR_Data: `read_ar_preview` with a "Preview (as uploaded)" caption. It is only shown when `upload` is in the session. An error from `read_ar_preview` goes to the banner.
  - Stage sheets, CA Final Actions and CA Review: `render_grid`, with `editable_decision=True` only on CA Review.
  - CA Review with a selected row: `st.columns([3, 2])` puts the grid on the left and the draft preview on the right (`get_draft`). The preview shows To and Subject with `st.text`, the body in `st.text_area(disabled=True)`, and the notes as `st.caption` lines. A 404 shows "No draft for this row."
- **Sheet tabs.** `st.segmented_control` (or a horizontal `st.radio`) in the `xl-sheets` container, below the grid. The labels are `Summary`, `AR_Data` (only with an upload), the five stage sheets, `CA Final Actions` and `CA Review ({awaiting_count})`.
- **Status bar.** It shows Ready / Running / "API not reachable", then `Run {id}`, `{n} rows`, "LLM configured" / "Rules only" from `health()`, and `Sum: {sum:,.2f}  Count: {count}` from `amount_stats` (the selected rows, or all rows of the active grid).
- **Health.** `health()` runs once per rerun inside a try. On an ApiError it sets `api_down = True`, which disables Run, Release and Open and shows the banner `"{message}. Start it with: uv run collections-api"`. The last loaded run stays rendered.
- **`?run=<id>` on first load.** If no run is in the session, `get_run`. A 404 gives the banner "Run not found: {id}" and deletes the query parameter.
- **Banners.** `st.error`, `st.success` or `st.info` under the ribbon, with plain text only.

- [ ] **Step 1: Write the failing AppTest tests**

Use `AppTest.from_file("src/collections_agent/ui/app.py", default_timeout=10)` and a `FakeClient` with the same methods as `CollectionsClient`. It returns canned dicts and records calls. Records: 2 drafted, 1 sent; summary `action_drafted=2`. Inject it with `at.session_state["client"] = fake` before `at.run()`.

```python
pytest.importorskip("streamlit")

def test_renders_empty(fake): at.run(); assert not at.exception; assert "TEST MODE" in "".join(m.value for m in at.markdown)
def test_run_flow(fake):
    at.session_state["upload"] = {"name": "ar.xlsx", "bytes": DATASET.read_bytes()}
    at.run(); at.button(key="run").click().run()
    assert fake.calls[0][0] == "start_run" and at.session_state["run_id"] == "r1"
    assert at.query_params["run"] == ["r1"] or at.query_params["run"] == "r1"
    assert at.session_state["sheet"].startswith("CA Review")
def test_api_down_keeps_last_run(fake):  # load run, then fake.health raises ApiError(0, "Cannot reach…"); rerun:
    # banner contains "Start it with: uv run collections-api"; at.button(key="run").disabled; session run still set; no exception
def test_unknown_run_param(fake):  # at.query_params["run"] = "nope-123456"; get_run raises ApiError(404, "run not found")
    # banner "Run not found: nope-123456"; "run" not in at.query_params; no exception
def test_release_guards(fake):  # run loaded; click key="release" with blank reviewer -> banner reviewer message, no "release" call;
    # with reviewer "Ann" and nothing changed -> banner "Set APPROVE or HOLD in the Decision column of CA Review first."
def test_open_recent_lists_runs(fake):  # File tab selectbox key="recent" options contain "r1 · 2026-03-25 · done"
```

Keys for these widgets are fixed: `run`, `release`, `recent`, `open_recent`, `reviewer`, `analyzer`, `as_of`, `sheet`.

- [ ] **Step 2: Run them to check they fail**

Run: `uv run pytest tests/test_ui_app.py -v`
Expected: FAIL (the app file doesn't exist).

- [ ] **Step 3: Implement `app.py` and `launch.py`**

Keep `app.py` to section functions (`_title()`, `_ribbon()`, `_formula_bar()`, `_sheet_area()`, `_sheet_tabs()`, `_status_bar()`, `_do_run()`, `_do_release()`), called in order at the bottom. AG Grid returns no value under AppTest, and `render_grid` already falls back to the original `df`.

- [ ] **Step 4: Run the tests to check they pass**

Run: `uv run pytest tests/test_ui_app.py -v`
Expected: PASS.

- [ ] **Step 5: Update the README**

Add a "Streamlit UI" section: `uv sync --extra ui`; `uv run collections-api` in one terminal and `uv run collections-ui` in another; open http://localhost:8501; `COLLECTIONS_API_URL` and `COLLECTIONS_UI_PORT`; one line saying Excel and the browser share runs (File ▸ Open recent). Update the test count in Quick start to the new total from `uv run pytest -q`.

- [ ] **Step 6: Run the whole suite**

Run: `uv run pytest -q`
Expected: every test passes (the 55 existing ones plus the new ones), with no skips when the `ui` extra is installed.

- [ ] **Step 7: Commit**

`git add src/collections_agent/ui/app.py src/collections_agent/ui/launch.py tests/test_ui_app.py README.md && git commit -m "feat(ui): Excel-style Streamlit app over the collections API"`

---

### Task 6: End-to-end check against the real API

**Files:** none, unless a defect turns up. A fix goes back to the owning task's file, with a test.

- [ ] **Step 1: Start both services**

Run `uv run collections-api` (port 8000) and `uv run collections-ui` (port 8501), with `COLLECTIONS_DATA` pointed at a scratch directory.
Expected: `GET http://127.0.0.1:8000/health` returns `{"status": "ok", ...}`, and `GET http://localhost:8501` returns 200.

- [ ] **Step 2: Do a run through the UI**

Upload `docs/Collection Email Automation Synthetic Data.xlsx`, choose the `rules` analyzer, and run.
Expected: the Summary shows Initial / R1 / R2 / R3 / Escalation = 1 / 2 / 5 / 6 / 202, Sent 187, Drafts 29. The CA Review tab label reads `CA Review (29)`.

- [ ] **Step 3: Review and release**

Set INV-2026-10010 to APPROVE and INV-2026-10199 to HOLD, and release as "Test Reviewer".
Expected: the banner reads "Released 1, held 1.", the summary shows Sent 188 / Drafts 28, and INV-2026-10199 is still editable.

- [ ] **Step 4: Check sharing, recent runs and API failure**

- Reload with `?run=<id>`: the same run reopens.
- File ▸ Open recent lists the run.
- Stop the API and rerun: the "API not reachable" banner appears and the sheets are still visible.
- Take a screenshot of the CA Review sheet for the hand-off.

- [ ] **Step 5: Commit any fixes**

Commit any fixes, each with its test, in the owning task's style.
