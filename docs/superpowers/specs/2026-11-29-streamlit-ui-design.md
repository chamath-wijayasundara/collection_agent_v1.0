# Streamlit UI for the collections agent: design

Date: 2026-11-29 · Status: draft for approval

## Intent

Business users (AR clerks, collections reviewers) should be able to run collections and review drafts in a browser **without feeling they have left Excel**. The Streamlit app is a second front-end on the existing FastAPI service (`src/collections_agent/api.py`), next to the Excel add-in (`excel_addin/`). There is one engine, one send log and one review gate, and two front-ends.

## Goals

- Every task the add-in supports works in the browser: upload the AR workbook, choose the analyzer and as-of date, run, watch progress, see the stage sheets, final actions and review sheet, set APPROVE / HOLD, release, and download `results.xlsx`, the CSVs and `audit.jsonl`.
- The look and feel of Excel: a green ribbon at the top, a name box and formula bar, grids with gridlines, column filters and frozen columns, sheet tabs at the bottom, a status bar.
- The same sheet names, columns, row filters and review-status text as the add-in (`excel_addin/src/rows.ts`), so a user who moves between Excel and the browser sees the same tables. *(My call:)* cell **values** are not passed through `safeText`. AG Grid can't run formulas, so the browser shows text as it is, without a leading apostrophe.
- Things the add-in can't do: open a previous run (including runs started from Excel), read the full draft email next to the review row, and a summary "dashboard" sheet.

## Non-goals

- Editing draft text before release (the API has no endpoint for it).
- Authentication or multi-user permissions. It is local and single-tenant, like the API today.
- Live email sending. TEST_MODE stays on, as the API enforces.
- Spreadsheet formulas or free-form cell editing. Only the Decision column can be edited.
- Replacing the Excel add-in.

## Anti-goals (a failure even if it works)

- Business logic in the UI: stage rules, review rules or decisions computed in Streamlit. The UI only displays what the API returns.
- Sheet names or columns that drift away from the add-in's.
- Customer email text or model output rendered as HTML (`unsafe_allow_html` on untrusted text). Untrusted text goes only into AG Grid text cells, `st.text`, `st.code` or a disabled `st.text_area`.
- A UI that looks like a generic Streamlit demo (the default sidebar, a "hamburger" menu, emoji headers).

## Constraints

- It talks to the API **over HTTP only** (`httpx`). Base URL `COLLECTIONS_API_URL`, default `http://127.0.0.1:8000`. Calls are made from the Streamlit server, so CORS doesn't apply.
- The API runs one job at a time (one lock) and keeps the status of a running job in memory. A run that is waiting on the lock shows as "running". The UI must cope with that.
- Python ≥ 3.11 and `uv`, as the project already uses.
- AG Grid **Community** features only (`enable_enterprise_modules=False`), MIT licence.

## Approaches

1. **Built-in `st.data_editor` with Excel-style CSS.** No extra dependency, but it has no column filters and no frozen columns, so it feels "Excel-ish" rather than Excel.
2. **`streamlit-aggrid` (AG Grid Community) with Excel-style CSS. Chosen.** Column filters, frozen columns, resizing, row selection, a dropdown cell editor and conditional cell styles. These are the Excel behaviours business users reach for first. The cost is one extra package and a little more code per sheet.
3. **An embedded spreadsheet (Handsontable / Univer).** The closest to Excel, but it needs a custom JS component, Handsontable needs a commercial licence, and formulas aren't needed. Rejected.

The user chose approach 2.

## Design

### Packaging

- New package `src/collections_agent/ui/`:
  - `app.py`: the Streamlit entry point (layout, state, events).
  - `client.py`: a typed HTTP client for the API (health, start_run, get_run, wait, get_draft, release, list_runs, download). It raises `ApiError(status, message)` and uses the same messages as `excel_addin/src/api.ts`.
  - `sheets.py`: pure table shaping, ported one-to-one from `rows.ts` (stage, final and review tables, plus the summary labels). It returns pandas DataFrames.
  - `grid.py`: AG Grid option builders (Excel theme, frozen columns, formats, cell styles, the Decision editor).
  - `excel.css`: the theme.
- An optional dependency group `ui`: `streamlit`, `streamlit-aggrid`, `httpx` (move `httpx` from dev to a runtime dependency of the group).
- A script `collections-ui` that starts `streamlit run` on `app.py` (port 8501). The README gets a "Streamlit UI" section: start `collections-api`, then `collections-ui`.
- `.streamlit/config.toml`: primary colour `#217346` (Excel green), a light theme, a white background, the toolbar hidden (`client.toolbarMode = "minimal"`).

### One small API addition (additive; the add-in is unaffected)

- `GET /runs?limit=20` returns the most recent runs, newest first: `run_id, status, as_of_date, analyzer, started_at, action_sent, action_drafted, action_failed`.
- *(My call; the change stays inside `api.py`.)* At `POST /runs`, the API writes `<runs>/<run_id>/status.json` with `{status, analyzer, as_of (requested or null), started_at (UTC ISO)}` and updates it to `done` or `failed` (+ `error`) when the run ends. `GET /runs` and `GET /runs/{id}` read that file when the in-memory status is missing, so failed runs survive an API restart and a shared `?run=` link shows "failed" rather than 404. Runs from before this change, which have only `run.json`, are listed with `started_at` from the `run.json` file time. `as_of_date` comes from `summary` once the run is done, otherwise from the requested value or "Controls". This drives **File ▸ Open recent**, so a run started from Excel can be reviewed in the browser and the other way round.
- A test for it is added to `tests/test_api_and_review.py`.

### Screen layout (top to bottom)

```
┌──────────────────────────────────────────────────────────────────────────────┐
│ ▣ Collections Agent — results_20261129-ab12cd34.xlsx          TEST MODE      │  title bar (green)
├──────────────────────────────────────────────────────────────────────────────┤
│  File   Home   Review                                                        │  ribbon tabs
│ ┌Workbook────────┐┌Run──────────────────────┐┌Export──────────────────────┐ │
│ │[Upload .xlsx]  ││Analyzer[auto▾] As of[📅]││[results.xlsx][CSV][Audit]  │ │  ribbon groups
│ │[Open recent ▾] ││[▶ Run Collections]      ││                            │ │
│ └────────────────┘└─────────────────────────┘└────────────────────────────┘ │
├──────────────────────────────────────────────────────────────────────────────┤
│ [INV-2026-10010 ] fx │ Customer says they paid on 20 Mar; remittance attached │  name box + formula bar
├──────────────────────────────────────────────────────────────────────────────┤
│    A            B               C        D          E        F ...           │
│ 1  Document No. Customer Name   Stage    Amount     ...      (AG Grid)       │  active sheet
│ 2  ...                                                                       │
├──────────────────────────────────────────────────────────────────────────────┤
│ ◂ ▸ │ Summary │ AR_Data │ CA Initial │ CA R1 │ … │ CA Final Actions │ CA Review (29) │  sheet tabs
├──────────────────────────────────────────────────────────────────────────────┤
│ Ready · Run 20261129-ab12cd34 · 216 rows · LLM configured      Sum: 1,204,500.00 │  status bar
└──────────────────────────────────────────────────────────────────────────────┘
```

- **Ribbon.** `st.tabs` styled as ribbon tabs. Each group is a bordered `st.container` with a small caption under it, as in Excel. The **File** tab has Open recent, New (clear the session) and the API URL with a health check. **Home** has Workbook, Run and Export. **Review** has the reviewer name, "Set all awaiting to APPROVE / HOLD" and **Release decisions**.
- **Name box and formula bar.** A read-only line showing the selected row's Document Number and the full text of its longest text field (the reply summary or review reason), so a long cell can be read, as in Excel's formula bar.
- **Grid.** AG Grid with the Excel theme: Calibri / "Segoe UI" 11px, a row height of 20px, thin grey gridlines, a grey header with row numbers in the first pinned column, column letters (A, B, C…) shown above the header names, the first two data columns frozen (pinned), a filter on every column, sortable and resizable columns, single-row selection, and a total row count. Amount uses `#,##0.00` and dates `YYYY-MM-DD`.
- **Sheet tabs.** A horizontal `st.radio` (or `st.segmented_control`) styled as Excel tabs **at the bottom**, under the grid. The active tab is white with a green underline. CA Review shows the count awaiting review in its label.
- **Status bar.** "Ready", "Running… 42 s" or "API not reachable", plus the run id, the row count of the active sheet, LLM configured / rules only and, as in Excel, **Sum / Count** of the Amount column for the selected rows (or all rows when none are selected).

### Sheets

| Tab | Source | Notes |
|---|---|---|
| Summary | `summary` from the run | KPI tiles in the style of Excel cards (Initial / R1 / R2 / R3 / Escalation counts, Sent, Drafted, Ignored, Failed, Replies matched), using the add-in's `SUMMARY_LABELS`, plus a small bar chart of invoices by stage. |
| AR_Data | the uploaded workbook, read locally with pandas (read-only) | It is shown before the run, so the user sees "their workbook" first. *(My call:)* it shows the sheet named `AR_Data` if there is one (case-insensitive), else the first sheet, with raw headers. It is labelled **Preview (as uploaded)**: it shows the input, not what the engine read. Hidden when the run was opened from Open recent and no upload is in the session. |
| CA Initial … CA Escalation | `stageTable` columns | One sheet per stage. |
| CA Final Actions | `finalTable` columns | Final Action cell colours: SENT green, DRAFTED amber, FAILED red, IGNORED grey. "Human Review Needed = Yes" in amber. |
| CA Review | `reviewTable` columns | Decision is the only editable column (a dropdown: blank / APPROVE / HOLD). *(My call, matching the add-in and the API:)* it can be edited on every row whose final action is still `DRAFTED`, **including held rows**, so a HOLD can later be released as APPROVE. Rows already SENT are greyed out and locked. "Set all awaiting" touches only rows with no decision yet. Selecting a row opens a **draft preview** panel on the right (To, Subject, body in a disabled text area, reviewer notes) from `GET /runs/{id}/drafts/{doc}`. |

### Flows

- **Run.** Upload → the AR_Data tab appears → Run Collections → `POST /runs` → poll `GET /runs/{id}` every 1.5 s, with elapsed seconds in the status bar and the ribbon disabled → when done, show the Summary tab, or **CA Review** when there are drafts, as the add-in does. A failed run shows the API's error text in an `st.error` banner under the ribbon.
- **Release.** The reviewer name is required. Decisions are read from the grid. A confirmation `st.dialog` shows "Release 12, hold 3?" → `POST /release` → re-fetch the run → a banner shows "Released 12, held 3" and lists any per-row errors from the API (such as cooldown blocks).
- **State.** `run_id` lives in `st.session_state` and in the URL query parameter `?run=`, so a refresh or a shared link reopens the same run. The reviewer name is kept in the session.
- **API down.** The status bar shows "API not reachable", with a banner telling the user to start it with `uv run collections-api`. Buttons are disabled, and File ▸ API URL lets the user retry.

### Testing

- `tests/test_ui_sheets.py`: table shaping, matching the add-in's column order and the review-status rules.
- `tests/test_ui_client.py`: `httpx.MockTransport` for error mapping, timeouts and the polling loop.
- `tests/test_ui_app.py`: a smoke test with `streamlit.testing.v1.AppTest` against a stubbed client (it renders, the API-down banner shows, the run flow reaches the Summary tab). AG Grid output isn't checked there.
- The API test for `GET /runs`.
- Manual check: run the real API and UI on `docs/Collection Email Automation Synthetic Data.xlsx` with `--analyzer rules` and compare the counts with the README (187 sent / 29 drafted).

## Left to the builder

- The exact CSS selectors and spacing, and whether the sheet-tab strip uses `st.radio` or `st.segmented_control`.
- How grid selection feeds the formula bar and status bar (the AG Grid return value on each rerun is fine).
- Any caching of `GET /runs/{id}` between reruns.
