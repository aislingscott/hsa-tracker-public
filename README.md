# HSA Tracker

Extract HSA receipts and Explanation-of-Benefits (EOB) PDFs with Claude, then log them to a Google Sheet.

Drop insurance/medical PDFs into an inbox folder and the tool classifies each one (EOB vs. receipt), uses Claude to pull out the date, patient, provider, service description, and amounts, renames and files the PDF into a per-year folder, and appends a row (with hyperlinks to the source files) to a Google Sheet.

## Features

- **AI extraction** — uses Claude to read messy PDF text and return structured fields.
- **Deduplication** — hashes each file (SHA-256) so the same PDF is never processed twice.
- **Reconciliation** — matches sheet rows against bank/card statements to fill in payment info.
- **Superbill support** — expands a single superbill PDF into multiple line items.
- **Google Sheets sync** — writes rows with clickable `HYPERLINK` formulas and a totals/per-year summary.
- **Resilient** — retries transient Google API network errors with exponential backoff.

## Requirements

- Python ≥ 3.11
- An [Anthropic API key](https://console.anthropic.com/settings/keys)
- Google Cloud OAuth credentials (`credentials.json`) with the Sheets + Drive (read-only) scopes
- A Google Sheet to write to

## Setup

1. **Install dependencies** (this project uses [uv](https://docs.astral.sh/uv/)):

   ```bash
   uv sync
   ```

2. **Configure environment** — copy the example and fill in real values:

   ```bash
   cp .env.example .env
   ```

   | Variable | Description |
   | --- | --- |
   | `ANTHROPIC_API_KEY` | Your Anthropic API key |
   | `SPREADSHEET_ID` | The Google Sheet doc ID to log to |
   | `INBOX_PATH` | Folder to watch for new PDFs |
   | `HSA_ROOT` | Root of the per-year `YYYY HSA/` folders |
   | `HSA_PATIENT_NAME` | *(optional)* Who this HSA is for: the Patient on rows whose document doesn't name one (Amazon orders). `process --patient NAME` overrides it for one run. |
   | `SHEET_NAME` | *(optional)* Sheet tab to write to (default `HSA`) |
   | `STATEMENT_GLOB` | *(optional)* Filename glob for `reconcile`'s statement PDFs (default `*-statements-*.pdf`) |
   | `STATEMENT_MERCHANTS_EXTRA` | *(optional)* Extra `\|`-separated regex of merchant names to treat as medical |
   | `STATEMENT_EXCLUDE_EXTRA` | *(optional)* `\|`-separated regex of merchants to never treat as medical |

3. **Google OAuth** — the tool signs in to Google as you, with your own OAuth client. One-time setup in the [Google Cloud Console](https://console.cloud.google.com/):

   1. Create a project (or pick an existing one).
   2. **APIs & Services → Library**: enable the **Google Sheets API** and the **Google Drive API**.
   3. **APIs & Services → OAuth consent screen**: choose **External**, fill in an app name and your email, and add yourself under **Test users**. You don't need to publish the app.
   4. **APIs & Services → Credentials → Create credentials → OAuth client ID**: application type **Desktop app**. Download the JSON and save it as `credentials.json` in the project root.

   On first run the tool opens a browser to authorize and caches the result in `token.json`. It asks for two scopes: read/write access to your spreadsheets, and **read-only** access to Drive (used only to look up file IDs for the sheet's links).

   > While the consent screen is in **Testing** mode, Google expires the sign-in after 7 days. The tool notices and opens the browser to sign in again.

4. **Google Drive for desktop** — keep `HSA_ROOT` inside a folder synced by Google Drive for desktop. The `HYPERLINK`s in the sheet are built by looking each filed PDF up in Drive by name.

5. **Sheet** — create an empty Google Sheet, put its ID in `SPREADSHEET_ID`, and run `uv run python hsa.py reset` once to write the header row (on the `SHEET_NAME` tab, or the first tab if there is none by that name). See [Sheet layout](#sheet-layout) for what the columns hold.

6. **More than one person** *(optional)* — to track a second person's HSA (their own inbox, folders, sheet and patient name) with the same API key, put just the settings that differ in a second file such as `.env.partner` and point `HSA_ENV` at it for that run:

   ```bash
   HSA_ENV=.env.partner uv run python hsa.py process
   ```

   Values in that file override `.env`; everything else is shared. Files named `.env.*` are gitignored.

## Sheet layout

The tool owns columns **A–J** of the tab. `reset` writes this header row; don't rename or reorder the columns.

| Col | Header | What goes in it |
| --- | --- | --- |
| A | Date | Date of service (or order date for Amazon). |
| B | Patient | Who the service was for. |
| C | Provider | Doctor, clinic, lab, pharmacy, or `Amazon`. |
| D | Service Description | Short description of the service or items. |
| E | Patient Responsibility | What you owe, from the EOB or receipt. |
| F | Paid Amount | What you actually paid. |
| G | EOB File | Link to the filed EOB PDF. |
| H | Receipt Filename | Link to the filed receipt PDF. |
| I | Payment Date | When it was paid (filled by receipts or `reconcile`). |
| J | Notes | Extra details: currency conversion, Amazon item breakdown, warnings. |

Below the last data row, after one blank row, the tool keeps a **Totals** block: Owed (column E) and Spent (column F) per year and for all years. It's rewritten on every run, so don't type anything below your data.

A row where Patient Responsibility is filled but Paid Amount is blank means you still owe it; `todo` lists those.

## What works with which documents

| Document | Support |
| --- | --- |
| Insurance EOBs | Any insurer. Prompt examples and the automatic over-extraction check are tuned for **Aetna**; for other insurers the check is skipped, so use `--confirm` and review amounts. |
| Provider receipts | Any provider. |
| Amazon order summaries | Amazon.com order-summary PDFs. |
| Card statements (`reconcile`) | Chase-style PDFs: a `YYYYMMDD` date in the filename and lines like `MM/DD  MERCHANT  1,234.56`. Other issuers may need `TXN_RE` in `hsa.py` adjusted. |

## Usage

Run the tool with `uv run`. The default command is `process`.

```bash
# Process every new PDF in $INBOX_PATH
uv run python hsa.py

# Process a specific file or folder
uv run python hsa.py /path/to/file.pdf

# Preview extraction without writing anything
uv run python hsa.py --dry-run
```

### Commands

| Command | What it does |
| --- | --- |
| `process [path ...]` | Classify, extract, file, and log PDFs (default). Ends with a run summary. |
| `reconcile` | Match sheet rows against bank/card statements to fill in payments. |
| `superbill [path]` | Expand a superbill PDF into individual line items. |
| `rename --folder DIR` | One-shot rename of existing PDFs. |
| `totals` | Recompute the totals / per-year summary block. |
| `todo` | List what the sheet still needs: rows owed but not paid, rows without a date. |
| `links` | Rebuild `HYPERLINK` formulas for plain-text filenames. |
| `migrate` | Migrate a legacy 4-column sheet to the current 10-column layout. |
| `reset` | **Wipe** the HSA tab and write a fresh header row. |

Useful `process` flags: `--type {eob,receipt}` (override classification), `--confirm` / `--yes` (review or auto-accept), `--no-move` (don't rename/move), `--force` (reprocess an already-seen file), `--patient NAME` (who this run is for, used as Patient on Amazon rows). See `uv run python hsa.py <command> --help` for the full list.

Every `process` run ends with a **run summary**: how many files were filed, which were skipped or failed and why, and what to check. That covers rows read from a scan, amounts converted from euros, and EOBs whose amounts don't add up. It also lists files in the folder that aren't PDFs, such as photos, which are never read. After a real run it adds a **to-do list from the sheet**: rows owed but not yet paid, by year and provider. `todo` prints that list on its own. Both end with a link to the sheet.

### Amazon HSA/FSA purchases

Amazon order-summary PDFs are a third document type handled by the same `process` command, so
they land in the **same** HSA Tracker sheet as EOBs and receipts — one unified ledger of all
HSA spending. Drop an Amazon invoice PDF into the inbox and run `uv run python hsa.py` like any
other document; it is auto-classified as `amazon` (or force it with `--type amazon`).

For each order the tool uses Claude to pick out the HSA/FSA-eligible items and their category
(judged on medical merit — beyond Amazon's own often-incomplete "FSA or HSA eligible" flag),
prorates the order's discounts and sales tax onto them, and appends **one row per order**:
`Provider = Amazon`, `Service Description` = the item (or a category summary for multi-item
orders), `Patient Responsibility` = `Paid Amount` = the eligible total, the invoice PDF as the
`Receipt Filename`, and the per-item breakdown in `Notes`. Because the purchase is paid at
checkout, the row is complete on arrival (owed == paid) and `reconcile` leaves it alone.

Eligible amount per item = `(total_before_tax + tax) × item_price / subtotal` — the true
reimbursable cost of goods plus tax, after Subscribe & Save / promo discounts and *ignoring*
any gift-card payment (a gift card is a payment method, not a discount). The order date comes
from the canonical filename (`YYYY-MM-DD_<order-id>.pdf`) when present, else the PDF's
"Order placed" line. Filed PDFs are renamed to `YYYY-MM-DD_amazon_<slug>.pdf` under `YYYY HSA/`.

## Data & privacy

This tool handles personal medical and financial data. The following are **gitignored** and never committed:

- `.env` — API keys and local paths
- `credentials.json`, `token.json` — Google OAuth secrets
- `processed.json` — the dedup ledger
- `sheet_backup_*.json` — snapshots of the sheet (contain PHI/payment data)
- `data/` — CSV exports of the sheet (contain PHI/payment data)

Keep those files out of version control. If you want to back up the sheet snapshots, store them somewhere private/encrypted.

**If you fork this repo, keep your fork private.** Gitignore only protects files that were never committed: once a CSV export, backup or `.env` lands in a commit, it stays in the git history even after you delete it. Before every commit, check `git status` for anything under `data/` or ending in `.json` or `.env`.

Document text is sent to the Anthropic API for extraction (and, for scans, the PDF itself). See [pdf-vs-ocr-costs.txt](pdf-vs-ocr-costs.txt) for when the whole PDF is sent and what it costs.

## License

[MIT](LICENSE)
