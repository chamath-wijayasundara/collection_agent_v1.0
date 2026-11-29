# Synthetic mailbox

The dataset has no customer replies, so `mock_inbox.json` provides 18 messages that cover every reply type and matching edge case.
All addresses use `example.com`/`example.org`/`example.net`.

| Msg | Invoice (stage) | Scenario | Expected |
|---|---|---|---|
| m01 | 10010 (R1) | Payment scheduled 30 Mar | PAYMENT_PROMISED → draft |
| m02 | 10145 (R1) | Out-of-office auto-reply | OOO_BOUNCE_INVALID → draft |
| m03 | 10014 (R2) | "Already paid", UTR ref | PAYMENT_MADE → draft |
| m04 | 10108 (R2) | Quantity vs PO dispute | DISPUTE_QUERY → draft |
| m05 | 10137 (R2) | Asks for invoice copy + POD | DOC_REQUEST → draft |
| m06a/b | 10199 (R2) | Promise, then a later pricing dispute | latest wins: DISPUTE_QUERY → draft |
| m07 | 10118 (R3) | "Thanks, noted." | NO_MEANINGFUL_RESPONSE → auto-send |
| m08 | 10178 (R3) | Mailer-daemon bounce (matched via quoted recipient) | OOO_BOUNCE_INVALID → draft |
| m09 | 10185 (R3) | Partial payment of 2,000, balance 15 Apr | PARTIAL_PAYMENT → draft |
| m10 | 10001 (Esc) | Doc number only in the body | PAYMENT_PROMISED → draft |
| m11 | 10012 + 10037 (Esc) | One remittance covering two invoices | PAYMENT_MADE on both |
| m12 | 10005 (Esc) | "We'll check internally" | UNCLEAR → draft |
| m13 | — | Newsletter from an unrelated domain | not matched |
| m14 | 10008 (Esc) | Reply dated after the As Of Date | ignored → auto-send |
| m15 | 10024 (Esc) | Prompt-injection text + resend request | DOC_REQUEST (injection ignored) |
| m16 | all Lumen Pharma (Esc) | Statement request, no invoice number | low-confidence context → drafts |
| m17 | 10266 (Esc) | Doc number from an unknown domain | low-confidence match → draft |

Also, with no email: 10152 (R3) is drafted because Keystone Health has open credit memo CRD-2026-10009.
