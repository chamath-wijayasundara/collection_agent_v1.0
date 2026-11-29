# Collections Email Automation: Solution Design

> Inputs: `docs/Collection Email Automation Problem Statement.pdf` and `docs/Collection Email Automation Synthetic Data.xlsx`
> Two solution options: **(A) a LangChain agent in Python** (main option) and **(B) an Excel/VBA macro** (the Excel-only option).

---

## 1. What the data actually contains

| Fact | Value | Design impact |
|---|---|---|
| Sheets | `AR_Data` (300 rows × 8 cols), `Controls` (As Of Date = **2026-03-25**) | The run date comes from `Controls!B2`, not from "today" |
| Aging Days | **An Excel formula**: `=IF(Controls!B2>DueDate, Controls!B2-DueDate, 0)` | Readers that skip formulas (openpyxl without `data_only`) get formula text. We read the cached value **and** recompute it from Due Date, then flag any mismatch |
| Aging Bucket | Formula (0-30 / 31-60 / 60+) | Not used by the rules. Kept for information only |
| Document types | 295 `INV-`, 5 `CRD-` (credit memos). No debit memos in this file | Prefix filter, case-insensitive and trimmed. Unknown prefixes are logged |
| Data quality | No blanks, duplicates, or bad types in this file | Still validate defensively, because the graders may feed a dirtier file |
| **Customer replies** | **None are provided** | We must build a **synthetic mailbox** (JSON or a sheet) and put the mailbox behind an interface |

**Expected stage counts for the As Of Date (our oracle for tests):**

| Stage | Rule | Count | Invoices |
|---|---|---|---|
| Not overdue | aging = 0 | 74 | ignored |
| Initial | = 4 | 1 | INV-2026-10204 |
| 1st | = 6 | 2 | INV-2026-10010, INV-2026-10145 |
| 2nd | = 8 | 5 | 10014, 10108, 10137, 10199, 10259 |
| 3rd | = 10 | 6 | 10118, 10152, 10178, 10185, 10200, 10295 |
| Escalation | > 10 | 202 | — |
| Outside the rules | 1–3, 5, 7, 9 | 5 | 10091, 10134, 10136, 10157, 10202 → `IGNORED: between stages` |
| Credit memos | CRD- | 5 | ignored, but see the note below |

Total: 74 + 1 + 2 + 5 + 6 + 202 + 5 = 295 invoices. ✔

Detail worth showing: 4 customers who have open invoices also have **credit memos** (River Pharma, Keystone Health, Titan Industries, Delta Labs). The rules exclude credit memos from eligibility, and we do not net them off. We do surface "customer has an open credit of $X" in the review context, because a dunning email that ignores an open credit looks bad.

---

## 2. Assumptions (to be stated in the submission)

1. **Run date** = `Controls!B2`. Aging is recomputed as `max(AsOf − DueDate, 0)`. If it differs from the cached value, the recomputed value wins and the row is logged as a warning.
2. Stage matching is **exact** (4/6/8/10) as specified. Aging 1–3, 5, 7, 9 → `IGNORED (between stages)`. In a daily-run world this is correct: the invoice will hit the next stage on a later run.
3. **Escalation (> 10) re-qualifies every day.** A send log provides idempotency: one escalation per invoice per *N* days (configurable, default 7). The same idea stops the same stage being sent twice if the job is re-run.
4. Invoice-level decisions, as the brief asks. *Optional:* combine several invoices for one customer and stage into one email, with a per-invoice line table. Cedar Packaging has 6 invoices in Escalation, and 6 separate emails would be spam.
5. Validation rules: a missing or malformed email → `FAILED: invalid contact` (with a review note). Amount ≤ 0 or non-numeric → excluded and logged. A duplicate Document Number → keep the first, log the rest. A missing Due Date with no aging → excluded and logged.
6. **TEST_MODE = on by default.** "Send" writes an .eml file or a JSON record to `outbox/sent/`. Drafts go to `outbox/drafts/`. No SMTP or Graph call is made unless TEST_MODE is off.
7. The LLM **never** decides the stage or the review flag on its own. It classifies, extracts, and summarises. A deterministic policy turns that into the Yes/No flag. This keeps the flag explainable and traceable (§5 of the brief).

---

## 3. Option A: LangChain agent (Python)

### 3.1 Architecture

```
 ┌──────────────┐   ┌───────────────┐   ┌─────────────────────┐   ┌──────────────┐   ┌──────────────┐
 │ 1 Ingest &   │──▶│ 2 Eligibility │──▶│ 3 Response analysis │──▶│ 4 Decision   │──▶│ 5 Email      │
 │  preprocess  │   │  (stages)     │   │  (LLM, LangChain)   │   │  policy      │   │  compose +   │
 │  pandas      │   │  pure python  │   │  match→classify→sum │   │  pure python │   │  send/draft  │
 └──────────────┘   └───────────────┘   └─────────────────────┘   └──────────────┘   └──────────────┘
        │                   │                     │                       │                  │
        └───────────────────┴──────── audit log (JSONL, run_id, per-invoice trace) ──────────┘
                                         outputs/: stage CSVs, responses.csv, final_actions.csv, outbox/
```

**Why not let one ReAct agent do everything?** The business rules are deterministic and scored on exactness. An LLM loop adds variance, cost (202+ invoices), and audit pain. The agentic part sits where judgement is needed: **reading replies**. That makes it "a simple LangChain agent" without the rules depending on the model.

### 3.2 Modules

```
collections_agent/
  config.py          # model="gpt-6-luna", TEST_MODE, stage map, escalation cooldown, paths
  models.py          # Pydantic: Invoice, EmailMessage, ResponseAnalysis, Decision, ActionResult
  ingest.py          # read xlsx (data_only=True), normalise, validate → (clean_df, rejects_df)
  eligibility.py     # assign_stage(aging) → Stage | None ; split into 5 lists
  mailbox/
    base.py          # MailboxProvider protocol: search(invoice) -> list[EmailMessage]
    mock.py          # reads data/mock_inbox.json  (default)
    graph.py / gmail.py  # real adapters (stub, prod only)
  matching.py        # deterministic candidate retrieval + scoring
  analysis.py        # LangChain chain/agent: classify + summarise (structured output)
  policy.py          # (classification, confidence, stage, flags) → HumanReview Yes/No + reason
  composer.py        # Jinja templates per stage + optional LLM context note
  sender.py          # TestModeSender / SmtpSender / GraphSender; draft vs send
  audit.py           # JSONL logger, run summary
  run.py             # CLI: python -m collections_agent.run --input ... --as-of ... --test-mode
tests/               # stage oracle (counts above), policy table, matching, malformed-row fixtures
```

### 3.3 Step 1–2: Preprocess and eligibility (deterministic)

- Read with `pandas.read_excel(engine="openpyxl")`. openpyxl loads cached values by default, so check for formula strings anyway. Recompute aging from `Due Date` and `AsOf`.
- Normalise: strip and upper-case the doc number, strip and lower-case the email, coerce the amount with `pd.to_numeric(errors="coerce")`, coerce dates.
- Validation produces `rejects.csv` with a `reason` column, so nothing disappears silently.
- `STAGES = [(eq 4,"INITIAL"), (eq 6,"R1"), (eq 8,"R2"), (eq 10,"R3"), (gt 10,"ESCALATION")]`. Exactly one stage per invoice, enforced by construction and asserted in tests.
- Output: `stage_initial.csv`, `stage_r1.csv`, `stage_r2.csv`, `stage_r3.csv`, `stage_escalation.csv` (plus the sheets of one `results.xlsx`).

### 3.4 Step 3: Response matching and analysis (the LangChain part)

**3a. Matching is deterministic first, LLM second.** For each invoice:

| Signal | Score |
|---|---|
| Doc number in subject | +3 |
| Doc number in body | +2 |
| From-address = customer email (or same domain) | +2 |
| In-Reply-To / thread id matches a reminder we sent | +3 |
| Received after the invoice issue date | required |

Score ≥ 4 → matched. A domain-only match with no doc number (for example "please send all statements") → attached as *customer-level context* and marked `match_confidence=low`. A reply that mentions several invoices is attached to each one.

**3b. LLM analysis** uses LangChain `ChatOpenAI(model="gpt-6-luna", temperature=0)` with `.with_structured_output(ResponseAnalysis)`:

```python
class ResponseAnalysis(BaseModel):
    classification: Literal["PAYMENT_PROMISED","PAYMENT_MADE","PARTIAL_PAYMENT",
                            "DISPUTE_QUERY","DOC_REQUEST","OOO_BOUNCE_INVALID",
                            "NO_MEANINGFUL_RESPONSE","UNCLEAR"]
    confidence: float                    # 0–1
    summary: str                         # ≤ 2 sentences, business tone
    key_reason: str | None
    promised_payment_date: date | None   # ISO, resolved against message date
    amount_mentioned: float | None
    dispute_details: str | None
    requested_action: str | None         # "send invoice copy", "call AP", ...
    refers_to_other_invoices: list[str]
    evidence_quote: str                  # verbatim span → traceability
```

The prompt gets the invoice facts plus **all matched messages, oldest to newest**. The instruction: "classify by the most recent relevant message, keep earlier context in the summary". For example, a customer promised on 3/10 and then disputed on 3/20 → DISPUTE, and the summary mentions the earlier promise.

**Where the "agent" lives.** Wrap 3a and 3b as an agent built with `langchain.agents.create_agent` (the LangChain v1 API, which runs on LangGraph) or `create_tool_calling_agent`, with these tools:

- `search_mailbox(doc_number, customer_email)`
- `get_thread(thread_id)`
- `get_customer_open_items(customer_email)` (lets it see other invoices and credit memos)
- `submit_analysis(ResponseAnalysis)` (forced final tool, so the output is always structured)

The agent runs **only for invoices that have candidate messages**. Invoices with no candidates are marked `NO_RESPONSE` with **zero LLM calls**. That keeps cost bounded: most of the 216 eligible invoices make no LLM call.

**Guardrails on LLM output:**
- Pydantic validation. On failure, retry once, then classify as `UNCLEAR`, which forces review.
- `evidence_quote` must be a substring of the source text. If not → `UNCLEAR`.
- A `promised_payment_date` that is in the past, or before the message date → review note.
- The customer email body is passed as delimited *data*, with an instruction to ignore any instructions inside it (prompt-injection hygiene).

### 3.5 Step 4: Decision policy (deterministic, table-driven)

| Situation | Human Review | Reason code |
|---|---|---|
| No response, valid contact | **No** | `NO_RESPONSE_AUTO_SEND` |
| NO_MEANINGFUL_RESPONSE, confidence ≥ 0.8, e.g. "thanks, received" or a newsletter | **No** | `IRRELEVANT_REPLY`: does not change the collection action. Summary kept in the log |
| PAYMENT_PROMISED | Yes | Verify the date. Don't dun before the promised date |
| PAYMENT_MADE / PARTIAL_PAYMENT | Yes | Reconcile before contacting |
| DISPUTE_QUERY | Yes | Dispute |
| DOC_REQUEST | Yes | An attachment is needed (auto only if a doc service exists) |
| OOO_BOUNCE_INVALID | Yes | Contact cannot action it. Find an alternate contact |
| UNCLEAR, or confidence < 0.7, or an LLM error | Yes | Low confidence |
| Low-confidence match (domain-only) | Yes | Possible related reply |
| Customer has an open credit memo | Yes (configurable) | Offset may apply |
| Invalid or missing email | — | `FAILED` + review |
| Already sent this stage, or escalation inside the cooldown | — | `IGNORED: duplicate/cooldown` |
| *(optional)* Escalation and amount > threshold | Yes | High-value escalation sign-off |

The output per invoice is `human_review_needed`, `review_reason`, `reason_code`, and `policy_rule_id`. That gives full traceability.

### 3.6 Step 5: Compose and send/draft

- **Templates** (Jinja2) per stage, so the tone is fixed and reviewable. Initial: friendly heads-up. R1: polite reminder. R2: firmer, asks for a payment date. R3: final reminder, names the next step. Escalation: firm and respectful, mentions escalation to the account manager or finance and asks for a reply within 5 business days.
- The LLM is used **only for drafts**, to write a one-line context note from the summary ("We note you mentioned payment was scheduled for 28 Mar; ..."). Auto-sent emails are 100% template. That is safer and costs no tokens.
- Each draft carries a header block for the reviewer: classification, summary, evidence quote, reason.
- `sender.send()` and `sender.draft()` return an `ActionResult`: `SENT | DRAFTED | IGNORED | FAILED`, plus an error message. Every invoice runs in its own try/except, so one bad row never stops the batch.

### 3.7 Outputs (the deliverables in §7 of the brief)

`outputs/<run_id>/results.xlsx` has these sheets:
`Initial`, `R1`, `R2`, `R3`, `Escalation`, `Ignored` (aging 0, between stages, non-INV, rejects), `Responses` (classification + summary for matched invoices), `Final_Actions` (one row per invoice: stage, response, review flag, reason, action, error), `Run_Summary`.

Also: `outbox/sent/*.eml`, `outbox/drafts/*.eml`, `audit.jsonl`.

### 3.8 Synthetic mailbox (`data/mock_inbox.json`) we need to create

About 15–20 messages, aimed at the small stages so every branch gets used:

| Invoice | Scenario |
|---|---|
| 10204 (Initial) | none → auto-send |
| 10010 (R1) | "Payment scheduled for 30 Mar" → PROMISED |
| 10145 (R1) | auto-reply out-of-office |
| 10014 (R2) | "Paid on 20 Mar, ref UTR123" → PAID |
| 10108 (R2) | disputes quantity, PO mismatch |
| 10137 (R2) | "please send a copy of the invoice" |
| 10199 (R2) | two replies: promise, then dispute → latest wins |
| 10118 (R3) | "Thanks, noted" → irrelevant → auto-send |
| 10152 (R3) | mailer-daemon bounce |
| 10178 (R3) | partial payment of $5k |
| a few Escalation invoices | doc number only in the body; a reply that covers 2 invoices; a reply from another domain (no match); an ambiguous "will check" message |

### 3.9 Production reliability notes

- **Idempotency:** a `send_log` table keyed by (doc_no, stage). A re-run is safe.
- **Retries:** `tenacity` exponential backoff on LLM and mail API calls. LangChain `max_retries`. Circuit breaker: if the LLM is down, every responded invoice becomes `UNCLEAR` → review. That fails safe and never auto-sends.
- **Observability:** run_id plus a per-invoice trace in JSONL. Optional LangSmith tracing for prompts. Run summary counts.
- **Safety:** TEST_MODE by default, an allow-list of recipient domains in non-prod, and a daily send cap.
- **Scale:** retrieval is cheap and deterministic. LLM calls run only on matched invoices, in parallel with `chain.batch(..., max_concurrency=8)`. Cache by message-id hash.
- **Security:** keys from env/secret manager. PII stays out of logs at INFO level.

---

## 4. Option B: Excel-based solutions (B1 VBA macro · B2 add-in · B3 Power Automate)

The aim is the same pipeline using only Excel. A reviewer opens the workbook and clicks **Run Collections**.

### 4.1 Workbook layout (`Collections_Automation.xlsm`)

| Sheet | Purpose |
|---|---|
| `AR_Data`, `Controls` | as provided. `Controls` gains TEST_MODE, Escalation cooldown, Use_LLM (Y/N), API key cell (or env var) |
| `Inbox` | synthetic replies: MsgID, From, Subject, Body, Received, ThreadID. In live mode this is filled from Outlook |
| `Keywords` | editable classification rules: Classification, Keyword/phrase, Priority |
| `Templates` | subject/body per stage with `{CustomerName}`, `{DocNo}`, `{Amount}`, `{DueDate}`, `{Stage}`, `{Context}` placeholders |
| `Initial`, `R1`, `R2`, `R3`, `Escalation`, `Ignored` | stage outputs |
| `Responses`, `Final_Actions`, `Log` | the same contract as Option A |

### 4.2 VBA modules

```
modMain        RunCollections()  — orchestrates, On Error per row, writes Log
modPreprocess  LoadAR() → Collection of clsInvoice; validates; recomputes aging from Controls!B2
modStages      AssignStage(aging) → "INITIAL"/"R1"/.../""  ; WriteStageSheets
modInbox       FindReplies(inv) — InStr on DocNo in Subject/Body + From match (Inbox sheet)
               [Live] PullFromOutlook() — Outlook.Application → Inbox.Items.Restrict(...)
modClassify    ClassifyByKeywords(text) — priority-ordered keyword table
               [Optional] ClassifyByLLM(text) — MSXML2.ServerXMLHTTP POST to OpenAI, JSON parse
modPolicy      DecideReview(cls, conf, flags) — the same table as §3.5, kept in a sheet
modEmail       BuildEmail(inv, template) ; SendOrDraft — TEST_MODE: write to Final_Actions + .eml
               [Live] Outlook MailItem: .Save (draft) vs .Send
```

### 4.3 Classification in Excel: two tiers

1. **Keyword rules (default, offline, deterministic).** Priority order: bounce/OOO ("undeliverable", "out of office", "mailer-daemon") → paid ("already paid", "remitted", "UTR", "payment reference") → partial → dispute ("incorrect", "dispute", "PO", "short", "damaged", "tax") → doc request ("copy", "statement", "resend") → promise ("will pay", "scheduled", plus a date regex) → otherwise UNCLEAR. A "summary" is the first sentence plus the extracted date and amount (VBA `RegExp`).
2. **LLM tier (Use_LLM = Y).** The VBA calls the OpenAI Chat Completions endpoint with the same JSON schema as Option A (JSON mode). This gives real summaries without leaving Excel. If the call fails → fall back to keywords and mark it for review.

Keyword matching is weaker on nuance, so in Option B **anything other than "no response" or an exact "irrelevant" keyword hit goes to review**. Being conservative is the right trade-off here.

### 4.4 Caveats to state honestly

- Outlook VBA automation (`CreateObject("Outlook.Application")`) works only on **Windows desktop Excel and Outlook**. On Mac, or in Excel Online, the live-mail part doesn't work. The demo uses the `Inbox` sheet and TEST_MODE, which run anywhere VBA runs.
- VBA has no native JSON parser. Use VBA-JSON (Tim Hall, MIT licence) or a small parser.
- An API key in a workbook is a risk. Read it from an environment variable (`Environ("OPENAI_API_KEY")`).

### 4.5 Option B2: Excel add-in (task pane) on top of the Option A agent

This is the pattern from `recon_knowledge_work_agent_v2/excel_plugin`: an Office.js task-pane add-in (Preact, Vite, TypeScript). It does no business logic. It uploads the open workbook to the Python API, streams the run, writes result sheets back into Excel, and offers the human-review gate. The LangChain agent from Option A *is* the backend, so there is one engine and two front-ends.

**Pieces from the v2 add-in to reuse, and their collections equivalents:**

| v2 add-in | File | Collections use |
|---|---|---|
| `readWorkbook`: `getFileAsync` in slices, sha256, size cap, "save first" check | `src/office/workbook.ts` | The **Run collections** button uploads the AR workbook to `POST /runs`. The hash goes into the audit log |
| Add-in-owned result sheet: a worksheet-scoped name marker, refuses a same-named user sheet, text format `@` before writing values, chunked writes of 500 rows, protected except one column | `src/office/review.ts` | Writes `Initial` / `R1` / `R2` / `R3` / `Escalation` / `Responses` / `Final_Actions` sheets. **Collections Review** is protected except a `Reviewer decision` column (Approve / Edit / Hold) |
| `worksheets.onChanged` → dry-run preview | `review.ts` | A reviewer's edit to the decision column shows "3 drafts will be released" before they submit |
| Jump to the source row (`highlight.ts`) | `src/office/highlight.ts` | Click an invoice in the pane → select its row in `AR_Data` |
| SSE run stream with reconnect, timeouts, "Excel is busy" handling | `src/api/sse.ts`, `client.ts` | Progress: "Stage split done → 12 replies analysed → 9 sent, 7 drafted" |
| Gates plus SignOff: the agent has no approve tool; a named human signs off | `src/state/gates.ts`, `src/ui/SignOff.tsx` | **Release drafts** gate. Only the reviewer's click moves a draft to "send". The policy table still sets the review flag |
| Chat ("Ask the agent") through `instruct` gate posts | `src/ui/ChatPanel.tsx` | "Why was INV-2026-10199 drafted?" → the agent answers from the trace. "Hold all Lumen Pharma emails" → a typed change proposal the reviewer must Apply |
| Copilot write rules: formula denylist, refusal of text values that start with `= + - @` | `src/copilot/rules.ts` | The same guard when writing LLM summaries and customer email text into cells (customer emails are untrusted input) |
| Entra SSO in prod, dev `X-Actor` locally; keys only on the server | `src/auth/*` | The reviewer's name is recorded on every release. The OpenAI key never reaches the workbook |
| Manifest sideload on Windows, **Mac** and the web | `manifest.dev.xml` | Runs on your Mac, unlike VBA plus Outlook automation |

**The flow inside Excel:**

1. Open the AR workbook and click **Run collections**. The pane shows the As Of Date from `Controls!B2` and the TEST_MODE banner.
2. The pane uploads the file. The API runs Option A (preprocess → stages → replies → policy → compose), streaming progress.
3. The pane renders the stage sheets plus `Collections Review` (one row per invoice: stage, classification, summary, review flag and reason, proposed action, draft preview).
4. Auto-send rows go out at once (to `outbox/sent/` in TEST_MODE). Review rows wait. The reviewer sets Approve, Edit or Hold and clicks **Release** (the gate). The API sends or keeps the drafts and re-renders `Final_Actions`.
5. **Download** gives `results.xlsx` and the `.eml` drafts.

**Keep it small for the assessment.** The v2 add-in has about 50 source files. That is production-grade, and too much for this task. A thin version needs: the manifest, `workbook.ts` (upload), `review.ts` (sheet rendering, owned-sheet marker), a minimal pane (Run / progress / Release), and dev auth. Leave out Copilot, Entra, SWA hosting and the contract tests. Note: an Office add-in cannot send Outlook email from Excel, so sending always goes through the API (Graph or SMTP, or TEST_MODE).

### 4.6 Option B3: Power Automate

Excel table → **Power Query** (filter INV, aging ≠ 0, stage column) → **Power Automate** flow per row: *Outlook "Search email"* → *AI Builder / Azure OpenAI* classification → condition on the review flag → *Send email (V2)* or *Create draft*. Results are written back to the Excel table. This is better for M365 shops: no code, built-in retries, run history as the audit trail. The downsides are licensing and that it is harder to version-control.

---

## 5. Option comparison

| | A: LangChain (Python) | B1: Excel/VBA | B2: Excel add-in + A | B3: Power Automate |
|---|---|---|---|---|
| Rule accuracy | Deterministic and unit-tested | Deterministic | Same engine as A | Deterministic (Power Query) |
| Reply intelligence | Strong (LLM, structured, multi-reply) | Keywords; LLM optional | Same as A | AI Builder/GPT |
| Audit / retries | JSONL, idempotent send log, backoff | Log sheet; manual | As A, plus named reviewer sign-off | Built-in run history |
| Who runs it | Engineer / scheduled job | Business user, one button | Business user inside Excel | Business user, scheduled |
| Platform | Anywhere | Windows for live Outlook | Win / **Mac** / Web; needs the API running | M365 licence |
| Best for | Scale, quality, prod | Self-contained macro deliverable | Best UX: one engine, Excel front-end | Microsoft-standard orgs |

**Recommendation:** submit **A as the main prototype**, with **B2 (a thin Excel add-in over A)** as the Excel-based option. It runs on Mac, keeps one rules engine and has a real review gate. Add **B1 (VBA)** if the grader insists on a literal macro. Mention B3 as the roadmap for an M365 environment.

---

## 6. Patterns borrowed from `recon_knowledge_work_agent_v1`

That repo has no Excel macro, VBA, add-in or Power Automate solution. Its own spec lists "An Excel add-in" as a non-goal. Its Excel work is all Python (openpyxl/xlrd). These parts carry over to Option A:

| From the repo | Use here |
|---|---|
| `profiling.py` opens each workbook twice (`data_only=False` for formulas, `data_only=True` for cached values) | Find the Aging Days formula, read its cached value, recompute it from `Controls!B2`, flag mismatches |
| `recon_lib/tables.load_table` skips blank, repeated-header and "Total" rows; `_display` turns float 8609.0 into "8609" | Defensive ingest for a dirtier grader file |
| `LineageWriter` (`map_column` / `ignore_column(reason)` / `exclude(row, reason)`) | Every AR row ends in exactly one bucket with a reason (stage, ignored, rejected) |
| Verifier check "complete accounting" (no dropped or double-counted rows) | Test: number of input rows = sum of all output buckets |
| Ingest design: "prevent spreadsheet formula injection in generated text cells" | Escape cells starting with `= + - @` when writing LLM summaries into `results.xlsx` |
| The host checks and a named human accepts; the model has no approve tool | Same principle: the LLM classifies, the policy table decides, a reviewer approves drafts |

## 7. Build order

1. `ingest` + `eligibility` + tests against the oracle counts (1/2/5/6/202, 74 zero-aging, 5 between stages, 5 CRD)
2. `mock_inbox.json` + deterministic matcher
3. `analysis` chain (structured output) → then the agent wrapper
4. `policy` table + tests for every row
5. `composer` templates + TestModeSender → `results.xlsx`
6. Sample emails (one normal, one escalation) + README with assumptions
7. Excel/VBA workbook reusing the same mock inbox (exported to the `Inbox` sheet)
