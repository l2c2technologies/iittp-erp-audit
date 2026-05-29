# iittp-erp-audit

A Google Apps Script that cross-references payment acknowledgement emails against the Koha "ERP duplicate/overpayment" SQL report (Report 168) and writes a styled audit sheet showing which Koha accountline each email confirms.

Runs as a container-bound script inside a Google Sheet, signed in as the library mailbox owner so it can search the mailbox via `GmailApp`.

## What it does

For each row in a Report 168 export, the script:

1. Searches the library mailbox for acknowledgement emails sent by the ERP workflow alerter that mention the patron's card number, within a window around the report's First Txn and Last Txn timestamps.
2. Parses the gateway transaction ID, transaction timestamp, mode, and mail-generation timestamp out of each match.
3. Writes a `Merged` tab joining the input rows with the parsed email fields.
4. Highlights which side of a duplicate pair (First or Last accountline) each email confirms, using exact gateway-reference equality as the primary match.

## Setup

1. Open the spreadsheet that holds the Report 168 export. Place the report in a tab named `input`, header row first.
2. Open `Extensions > Apps Script` and paste the contents of `reconcile_payments.gs` into a new script file.
3. Enable the Google Sheets API advanced service (`Services +` in the Apps Script editor, then add `Google Sheets API`).
4. Save.

The first run will also prompt for the necessary Gmail and Spreadsheet scopes.

## Usage

Run the `reconcilePayments` function from the Apps Script editor. The script writes its output to a tab named `Merged`. If the tab already exists it is cleared and rewritten.

Re-runs are safe: prior merged cells are broken apart and backgrounds cleared before each rewrite.

## Output

The `Merged` tab carries every column from `input` (with `Validity` dropped and `Txn Refs (in order)` split into `First ref` and `Last ref`), followed by five email-derived columns:

| Column        | Source                                                            |
|---------------|-------------------------------------------------------------------|
| `TXN_ID`      | Gateway transaction reference, parsed from the email body         |
| `TXN_TS`      | Gateway transaction timestamp, parsed from the email body         |
| `MODE`        | Payment mode (e.g. UPI)                                           |
| `TXN_MAIL_TS` | Email footer "generated at" timestamp                             |
| `TXN_MSG_ID`  | Gmail message identifier of the matched mail                      |

A header colour legend appears below the data:

* **Gold:** values sourced directly from Koha (`accountlines` and `action_logs`).
* **Lime green:** computed values.
* **Light blue:** values captured from acknowledgement emails.

## Matching logic

Two stages.

### 1. Exact gateway-reference match (primary)

The email's `TXN_ID` is compared for string equality against `First ref` and `Last ref`. The matching side has its `First/Last Txn` and `First/Last id` cells greened, and the corresponding ref cell is greened separately. `N/A` refs (pre-ERP placeholders) never match.

### 2. Closest-match by Transaction Timestamp (fallback)

When the input row carries no usable gateway references (both refs read `N/A`), the email's `TXN_TS` is compared by absolute time difference to the row's First Txn and Last Txn timestamps. The closer side wins; ties go to First.

### Double-post guardrail

When a single email's `TXN_ID` matches *both* `First ref` and `Last ref` (an identical-reference double-post, where the same gateway transaction was POSTed twice and recorded as two accountlines), the primary match would otherwise green both sides and assert two confirmed payments from one acknowledgement.

The script instead breaks the tie using the mail-generation timestamp (`TXN_MAIL_TS`), which empirically sits at a near-constant ~7 seconds before the accountline it actually acknowledges. The side whose accountline timestamp is closer to `TXN_MAIL_TS` wins; ties go to First. The other side is left ungreened.

### Pre-mail-era rows

Cards whose First Txn *and* Last Txn both predate the earliest email from the workflow alerter get their five email cells merged into a single centered, light-grey cell stating that the transactions predate the existing mail trail.

The earliest sender date is computed once and cached in a Script Property. To force recomputation (for example, after backfilling older mail), clear the matching Script Property from `Project Settings > Script Properties`.

## Limitations

* Matching depends on the email subject containing the literal token "Library Card No:" followed by the card number. Forwarded or reply mails (`Fwd:`, `Re:`) are excluded by the per-message gate.
* If a genuine duplicate (two distinct gateway references) has only one acknowledgement email in the mailbox, the missing-mail side is left ungreened.
* The fallback uses email `TXN_TS` not `TXN_MAIL_TS`, on the assumption that gateway timestamp is the closer semantic match to the accountline event. For pathological data where the two diverge widely, this can pick the wrong side.

## License

MIT. See [LICENSE](LICENSE).

Copyright (c) 2026 L2C2 Technologies.
