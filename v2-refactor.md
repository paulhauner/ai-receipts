# v2 Refactor Design

Status: Draft (simplified)
Branch: `v2-refactor`
Date: 2026-03-06

## 1) What v2 Must Do

1. Stay email-driven: inbox in, summary email out.
2. Generalize beyond rental-only bookkeeping.
3. Store source evidence in Google Drive for every processed email.
4. Write transactions to Google Sheets with links to Drive evidence.
5. Classify each transaction with two levels: `cost_centre` and `account`.
6. Keep implementation simple and operationally robust.

## 2) Minimal Data Model

Keep three tabs.

### 2.1 `Transactions` tab

Columns:

1. `transaction_date`
2. `description`
3. `amount` (positive income, negative expense)
4. `currency`
5. `cost_centre`
6. `account`
7. `vendor`
8. `source_folder_link` (Drive folder for this email)
9. `source_file_link` (specific file used for this row)
10. `notes`

### 2.2 `CostCentres` tab

Columns:

1. `cost_centre_name` (canonical)
2. `synonyms` (comma-separated)
3. `notes` (optional; used as LLM matching guidance)

### 2.3 `Accounts` tab

Columns:

1. `account_name` (canonical)
2. `synonyms` (comma-separated)
3. `notes` (optional; used as LLM matching guidance)

Notes:

1. No `active` column.
2. No tax-treatment column.
3. Any non-empty name row is considered available.

## 3) Google Drive Layout

Use a configured root Drive folder ID (selected by you in config), not a hardcoded folder name.

Per-email folder naming:

`YYYY-MM-DD__<subject_slug>__<message_uid_or_short_message_id>`

Inside each email folder:

1. `email.eml` (raw original message)
2. Attachment files prefixed with `attachment_`
3. Downloaded URL files prefixed with `download_`

On each transaction row:

1. `source_folder_link` points to the per-email folder.
2. `source_file_link` points to exact file that produced the transaction (PDF, CSV, `email.eml`, etc).

## 4) Processing Flow

1. Receive unread email.
2. Parse email + attachments + downloadable documents.
3. Read forwarded context from the email body and include it in extraction/classification input.
4. Load known cost centres from `CostCentres` and known accounts from `Accounts`, including their `notes` fields.
5. Run extraction + classification with LLM.
6. Validate rows.
7. Only after parsing/validation succeed, perform external writes: create Drive folder, upload files, then write new accounts (if needed) and append transactions.
8. Send detailed success email with summary and links.

If any step fails:

1. Stop processing that email.
2. Send detailed error email with failure step and error text.

Design note:

- Do as much processing as possible before writing to Drive/Sheets, so parsing failures do not leave partial artifacts behind.

## 5) Classification Strategy (`cost_centre` + `account`)

1. Match `cost_centre` against `CostCentres` and `account` against `Accounts`.
2. Use forwarded context in the email body for both fields.
3. Use `notes` and `synonyms` from `CostCentres`/`Accounts` as matching guidance for the LLM (for example: "all mowing invoices").
4. If forwarded context explicitly specifies either field, prefer it.
5. If `account` has no fit, create a new `account` in `Accounts` and use it on the transaction rows.
6. If `cost_centre` has no fit, use `Unassigned` (must exist in `CostCentres`).
7. Include any newly created accounts in the success reply email.

## 6) Retry Model

Keep it simple:

1. No built-in dedup layer.
2. If processing fails, resend the email.
3. If occasional duplicates appear, clean them manually in the sheet.

## 7) Error Handling Model (No Processing Log Tab)

Target behavior per email:

1. Full success: rows appended and success email sent.
2. Failure: no new rows appended; send failure email.

Practical note:

- Some external writes may still occur if a late step fails; keep write operations as late as possible to minimize this.

## 8) Email Reply Format

### Success email

1. Number of files stored to Drive.
2. Number of transactions added.
3. Exact transactions added to the sheet (full inserted row details).
4. Link to Drive folder.
5. List of any new accounts created.

### Failure email

1. Failed step (upload, extraction, classification, sheet write, etc).
2. Error details.
3. Link to Drive folder if it was created.

## 9) Implementation Plan

### Phase 1: Schema + Drive primitives

1. Create/validate `Transactions`, `CostCentres`, and `Accounts` tabs.
2. Add Drive folder/file upload helpers using configured root folder ID.
3. Add file naming helper for `attachment_` and `download_` prefixes.

### Phase 2: Extraction + classification

1. Load `CostCentres` and `Accounts` live from Sheets.
2. Update prompt/output schema for generalized bookkeeping with `cost_centre` + `account`.
3. Incorporate forwarded context handling, including explicit cost centre/account hints.
4. Add account auto-create flow for unmatched accounts.

### Phase 3: Write ordering + email responses

1. Complete parsing/validation before external writes.
2. Write new accounts (if any), then append transactions.
3. Send success/failure reply templates with folder/file links and new-account notes.

### Phase 4: Hardening

1. Edge-case handling (no attachments, bad PDF text, malformed outputs).
2. Small fixture-based tests around cost centre/account mapping and validation.

## 10) Decisions Locked From Your Feedback

1. Removed `Messages` tab.
2. Removed `Artifacts` tab.
3. Removed `ProcessingLog` tab.
4. Removed direction field.
5. Removed confidence/review fields.
6. Removed `tax_treatment` and `active` from classification tables.
7. Removed `processing_version`, `model_name`, `processed_at` fields.
8. Removed `YYYY/MM` folder nesting.
9. Use `.eml` storage for original email.
10. Removed `transaction_id` and automated deduplication.
11. Removed `source_file_name` from transactions.
12. Use configured Drive root folder ID instead of hardcoded top folder name.
13. Store files flat in each email folder with `attachment_` / `download_` prefixes.
14. Auto-create new `account` values when unmatched and mention them in success email.
15. Use forwarded context (including explicit cost centre/account instructions) during classification.
16. Removed `priority` from `CostCentres` and `Accounts`.
