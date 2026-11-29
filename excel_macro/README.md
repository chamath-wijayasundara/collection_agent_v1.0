# Excel macro: collection eligibility and recipients (Option B1)

`modCollectionsEligibility.bas` is a VBA module for the AR workbook. Its macro `RunCollectionsEligibility` works out which invoices are eligible for a collection reminder and who would get a collection email. It uses the same rules as the Python engine (`ingest.py` and `eligibility.py`) and needs no server, add-in or network. It never sends email.

## Install

1. Open `docs/Collection Email Automation Synthetic Data.xlsx` (or your own AR workbook) and save it as **Excel Macro-Enabled Workbook (.xlsm)**.
2. Open the VBA editor: **Alt+F11** on Windows, **Tools ▸ Macro ▸ Visual Basic Editor** on Mac.
3. **File ▸ Import File…** and choose `excel_macro/modCollectionsEligibility.bas`.
4. Run it from **Developer ▸ Macros ▸ RunCollectionsEligibility ▸ Run**. To make a one-click button, use **Developer ▸ Insert ▸ Button** and assign the macro to it.

The macro works on the active workbook, so you can also keep it in your Personal Macro Workbook and run it on any AR file.

## What it does

| Step | Rule |
|---|---|
| As Of Date | `Controls` row "As Of Date" (B2). If it is missing, today's date is used and a warning is logged |
| Columns | Found by header name, with the same spellings `ingest.py` accepts (`Customer Email`, `Document Number`, `Invoice Amount`, `Due Date` are required) |
| Invoices | Document Number starts with `INV-` (trimmed, any case). Other prefixes → IGNORED / `NON_INVOICE` |
| Bad data | Blank doc number, a non-numeric or ≤ 0 amount, or no usable due date → FAILED with a reason |
| Aging | Recomputed as max(As Of − Due Date, 0). If the cached `Aging Days` value disagrees, a warning is logged and the recomputed value wins |
| Duplicates | Exact duplicate → IGNORED. Same number with different values → FAILED, and the kept row goes to review |
| Stages | 0 → `NOT_OVERDUE`, 4 Initial, 6 R1, 8 R2, 10 R3, >10 Escalation. 1–3, 5, 7, 9 → `BETWEEN_STAGES` |
| Contact | An eligible invoice whose email is missing or invalid → FAILED / `INVALID_CONTACT` (nobody to mail) |
| Planned action | **Send**, or **Draft for review** when the workbook shows a reason: an open credit memo for the same customer (`OPEN_CREDIT`), a conflicting duplicate, or a blank customer name |

## Output sheets

The macro creates these sheets and refreshes them on each run. It marks its own sheets and will not overwrite a sheet with the same name that it did not create.

| Sheet | Contents |
|---|---|
| `EM Initial`, `EM R1`, `EM R2`, `EM R3`, `EM Escalation` | One list per reminder stage |
| `EM Mail List` | **Every invoice that gets a collection email**: stage, customer, To address, subject, planned action (Send / Draft for review), reason code and reason |
| `EM Recipients` | **Who gets mail**: one row per customer email, with the number of invoices, total amount, highest stage, max aging, send and review counts, and the invoice numbers |
| `EM Ignored` | Every row that is not mailed (IGNORED or FAILED), with the reason |
| `EM Summary` | Counts by stage and reason, and the data warnings |

Customer text is written as plain text, so a cell that starts with `=`, `+`, `-` or `@` never becomes a formula.

## Expected result on the provided dataset (As Of 2026-03-25)

| | Count |
|---|---|
| Initial / R1 / R2 / R3 / Escalation | 1 / 2 / 5 / 6 / 202 |
| Invoices that get a collection email | 216 |
| Distinct recipients | 73 |
| Planned Send / Draft for review | 207 / 9 (the 9 have an open credit memo for the same customer) |
| Ignored: not overdue / between stages / credit memos | 74 / 5 / 5 |

These numbers come from the Python engine on the same file. The macro applies the same rules.

## What it does not do

The macro does not read customer replies. The full workflow (match replies, classify, review gate, send or draft) is in the Python agent and the API (Options A and B2 in `docs/DESIGN.md`). There, replies turn 20 more of the 216 invoices into drafts (187 sent and 29 drafted in total). Use the macro to answer "who is due a reminder today, and to which address?" inside Excel. Use the agent to act on it.

## Checks

`tests/test_excel_macro.py` reads the `.bas` source and checks that its stage table, escalation threshold and subject lines match `eligibility.py` and `composer.py`, and that it uses nothing Windows-only (`Scripting.Dictionary`, `VBScript.RegExp`, Outlook). VBA itself cannot run in CI.

**Not yet run in a real Excel host.** Record the result when you test:

- [ ] Import and run on Windows Excel; the counts match the table above
- [ ] Import and run on Mac Excel
- [ ] A second run refreshes the `EM` sheets; a user sheet renamed to `EM Summary` is refused with a message
