# Collections Agent: Excel add-in (Option B2)

A thin Office.js task-pane add-in (TypeScript, Vite, no UI framework). It runs the Python collections agent on the open workbook and writes the results back into Excel. A named reviewer then approves or holds the drafts from a sheet. **All business logic stays in the Python API.** The pane only uploads, renders and relays the reviewer's decisions. Patterns are adapted from `recon_knowledge_work_agent_v2/excel_plugin`: sliced `getFileAsync` upload, add-in-owned sheets with a worksheet-scoped marker name, text format before values, a protected review sheet with one editable column, and only a human click releasing anything.

## What it does

1. **Run collections.** The pane reads the open workbook (`AR_Data` + `Controls`) and posts it to `POST /runs`. It polls until the run finishes, then writes these sheets:
   - `CA Initial`, `CA R1`, `CA R2`, `CA R3`, `CA Escalation`: the stage lists
   - `CA Final Actions`: one row per AR row (stage, reply, review flag and reason, action)
   - `CA Review`: the drafts awaiting review. The sheet is protected except the yellow **Decision** column (drop-down: APPROVE / HOLD)
2. **Review.** The reviewer reads the classification, the reply summary and the review reason, then sets Decision.
3. **Release.** The reviewer enters their name and clicks **Release decisions**. APPROVE moves the draft to "sent" (TEST_MODE: an `.eml` in `outbox/sent`). HOLD keeps it as a draft. Each decision is recorded with the reviewer's name and time in `run.json`, `results.xlsx` and `audit.jsonl`. The sheets are then re-rendered.

The run id is stored in the workbook's document settings, so Release still works after the pane is reopened.

## Run it (macOS, Windows or Excel on the web)

```bash
# terminal 1 - the Python API (repo root)
uv sync
uv run collections-api                    # http://127.0.0.1:8000, TEST_MODE always on

# terminal 2 - the pane
cd excel_addin
npm install
npm run certs                             # once: installs a localhost certificate that Office trusts
npm run dev                               # https://localhost:3100 (proxies /api to :8000)
```

Sideload `manifest.xml`:

- **Mac:** copy it to `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` (create the folder if needed), restart Excel, open the AR workbook, then **Insert > Add-ins > My Add-ins > Developer Add-ins > Collections Agent**. The **Collections** button appears on the Home tab.
- **Windows:** put the manifest in a shared folder and add it under **File > Options > Trust Center > Trusted Add-in Catalogs**. Then **Insert > My Add-ins > Shared Folder**.
- **Excel on the web:** **Insert > Add-ins > More Add-ins > Upload My Add-in**, then choose `manifest.xml`.

## Checks

```bash
npm run typecheck && npm test && npm run build     # tsc, vitest (sheet shaping, sanitising, decision parsing), production bundle
```

Already verified without Excel: the pane, icons and `/api` proxy served from `https://localhost:3100`, plus the full upload → run → release → download flow through the proxy. The Python suite (`uv run pytest`) covers the API.

**Not yet verified in a real Excel host** (needs a manual pass):
- [ ] The pane loads after sideloading on Mac, Windows and the web
- [ ] Sheets are created with the owner marker. A user sheet named `CA Review` is refused with a message
- [ ] `CA Review` is protected except the Decision column, and its drop-down offers APPROVE / HOLD
- [ ] Customer text starting with `=` shows as text, not a formula
- [ ] Release after reopening the pane, using the run id from document settings
- [ ] The results.xlsx download link opens on desktop (task-pane web views may block downloads; the file is also in `outputs/api/runs/<run_id>/`)

## Limits (by design for the prototype)

- Dev setup only: local API, dev certificate, no sign-in. For production you would add Entra SSO with the reviewer identity taken from the token rather than a text box, hosting on HTTPS, and a production manifest (see v2's `excel_plugin` README).
- An Office add-in cannot send Outlook mail. Sending always happens in the API (TEST_MODE here).
- The whole workbook is uploaded, but the API reads only `AR_Data` and `Controls`. The `CA ...` sheets from earlier runs are ignored.
