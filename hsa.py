#!/usr/bin/env python3
"""HSA receipt + EOB tracker: extract medical PDFs with Claude and log them to a Google Sheet."""
from __future__ import annotations

import argparse
import base64
import hashlib
import itertools
import json
import os
import re
import shutil
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

import anthropic
import gspread
import pdfplumber
import requests
from dotenv import load_dotenv
from requests.exceptions import RequestException
from google.auth.transport.requests import Request
from google.auth.exceptions import RefreshError
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from rapidfuzz import fuzz
from rich.console import Console
from rich.prompt import Confirm, Prompt
from rich.table import Table

PROJECT_DIR = Path(__file__).resolve().parent
load_dotenv(PROJECT_DIR / ".env", override=True)
# One tracker, several people: HSA_ENV names a second settings file (e.g.
# .env.partner) whose values -- inbox, HSA_ROOT, sheet, patient -- are layered
# over .env for this run, so shared settings like the API key stay in .env.
#   HSA_ENV=.env.partner uv run python hsa.py process
_PERSON_ENV = os.environ.get("HSA_ENV", "").strip()
if _PERSON_ENV:
    _p = Path(_PERSON_ENV).expanduser()
    _p = _p if _p.is_absolute() else PROJECT_DIR / _p
    if not _p.is_file():
        sys.exit(f"HSA_ENV={_PERSON_ENV}: no such settings file ({_p})")
    load_dotenv(_p, override=True)
ENV_FILES = ".env" + (f" + {_PERSON_ENV}" if _PERSON_ENV else "")

CONSOLE = Console()
CLAUDE_MODEL = "claude-haiku-4-5-20251001"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.readonly",  # to look up file IDs for hyperlinks
]
SHEET_HEADERS = [
    "Date", "Patient", "Provider", "Service Description",
    "Patient Responsibility", "Paid Amount",
    "EOB File", "Receipt Filename", "Payment Date", "Notes",
]
LEGACY_HEADERS = ["Date", "Expense Reason", "Amount", "File Name"]
HEADER_RANGE = "A1:J1"
NUM_COLS = 10
# Column letters for the three fields split out of the old free-text "Receipt File":
RECEIPT_COL = "H"   # Receipt Filename   (idx 7)
PAYDATE_COL = "I"   # Payment Date       (idx 8)
NOTES_COL = "J"     # Notes              (idx 9)


# ---------- config ----------
def cfg(key: str, required: bool = True) -> str:
    val = os.environ.get(key, "").strip()
    if required and not val:
        sys.exit(f"Missing {key} in {ENV_FILES} (in {PROJECT_DIR})")
    return val


def default_patient() -> str:
    """Name recorded as Patient on rows whose document doesn't name one (Amazon
    orders): the person this run is for. `process --patient NAME` sets it for one
    run; otherwise HSA_PATIENT_NAME in .env; blank if neither is set."""
    return cfg("HSA_PATIENT_NAME", required=False)


# ---------- PDF + hashing ----------
def read_pdf_text(pdf_path: Path) -> str:
    with pdfplumber.open(pdf_path) as pdf:
        # dedupe_chars() drops the overlapping copies some PDFs use to fake bold
        # text, which pdfplumber otherwise reads as "TThhaannkk yyoouu".
        return "\n".join((p.dedupe_chars().extract_text() or "") for p in pdf.pages)


def garbled_ratio(text: str) -> float:
    """Share of words that look like OCR damage: letters mixed with digits or
    stray symbols inside a word ("S1IC", "PA|:", "1AX"). Clean PDFs in the
    sample inbox score 0-0.035; a badly OCR'd till receipt scored 0.114."""
    words = [w.strip(".,:;()'\"!?*-") for w in re.findall(r"\S+", text)
             if re.search(r"[A-Za-z]", w) and len(w) >= 3]
    if not words:
        return 0.0
    bad = sum(1 for w in words
              if re.search(r"[A-Za-z][0-9|\\]+[A-Za-z]|[|\\]", w)
              or re.search(r"[0-9][A-Za-z]{1,2}[0-9]", w))
    return bad / len(words)


GARBLED_THRESHOLD = 0.08


def file_hash(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def load_processed() -> dict:
    f = PROJECT_DIR / "processed.json"
    return json.loads(f.read_text()) if f.exists() else {}


def save_processed(d: dict) -> None:
    (PROJECT_DIR / "processed.json").write_text(json.dumps(d, indent=2))


# ---------- transient-error retries ----------
# Builtin ConnectionError covers ConnectionResetError/ConnectionAbortedError;
# RequestException covers requests' own ConnectionError/ChunkedEncodingError;
# TimeoutError covers socket timeouts. These are the transient failures the
# Google Sheets/Drive APIs throw on a network blip -- worth retrying.
_TRANSIENT_ERRORS = (ConnectionError, RequestException, TimeoutError)


def with_retries(fn, *args, _tries: int = 4, _base: float = 2.0, **kwargs):
    """Call fn(*args, **kwargs), retrying transient network errors with
    exponential backoff. Re-raises the last error if all attempts fail."""
    for attempt in range(_tries):
        try:
            return fn(*args, **kwargs)
        except _TRANSIENT_ERRORS as e:
            if attempt == _tries - 1:
                raise
            wait = _base * (2 ** attempt)
            CONSOLE.print(
                f"[yellow]Transient network error ({e}); "
                f"retry {attempt + 1}/{_tries - 1} in {wait:.0f}s…[/yellow]"
            )
            time.sleep(wait)


# ---------- Claude ----------
def claude_client():
    return anthropic.Anthropic(api_key=cfg("ANTHROPIC_API_KEY"))


def _strip_fences(s: str) -> str:
    s = s.strip()
    if s.startswith("```"):
        s = re.sub(r"^```(?:json)?\n?", "", s)
        s = re.sub(r"\n?```\s*$", "", s)
    return s.strip()


def _parse_json_lenient(raw: str) -> dict:
    """Parse JSON, tolerating extra text after the JSON object (Claude sometimes
    appends commentary after the closing brace)."""
    s = _strip_fences(raw)
    # Find first '{' and use raw_decode so trailing text is ignored.
    start = s.find("{")
    if start < 0:
        raise ValueError(f"No JSON object found in:\n{raw[:500]}")
    decoder = json.JSONDecoder()
    obj, _end = decoder.raw_decode(s[start:])
    return obj


def claude_json(client, prompt: str, text: str, pdf: Path | None = None) -> dict:
    """Run a JSON-returning prompt over a document's extracted text, or, when
    `pdf` is given, over the PDF itself: Claude then reads each page as an image
    too, which handles scans and photos that have no usable text layer. That
    costs several times more input tokens, so it is only a fallback."""
    if pdf is not None:
        data = base64.standard_b64encode(pdf.read_bytes()).decode("ascii")
        content = [
            {"type": "document",
             "source": {"type": "base64", "media_type": "application/pdf", "data": data}},
            {"type": "text", "text": prompt},
        ]
    else:
        # Haiku 4.5 has 200k input context; large EOBs run ~50k chars. Be generous.
        content = f"{prompt}\n\n--- DOCUMENT TEXT ---\n{text[:80000]}"
    msg = client.messages.create(
        model=CLAUDE_MODEL,
        max_tokens=8192,
        messages=[{"role": "user", "content": content}],
    )
    raw = "".join(b.text for b in msg.content if getattr(b, "type", None) == "text")
    return _parse_json_lenient(raw)


CLASSIFY_PROMPT = """You will be given the text of a healthcare-related PDF. Classify it as ONE of:
- "eob"     -- Explanation of Benefits from an insurance company. Usually says "Explanation of Benefits", "EOB", or "This is not a bill".
- "receipt" -- A healthcare provider's payment receipt or bill (doctor, clinic, lab, hospital, therapist, optician). Shows actual payment (credit card, check, etc.) for a medical service. Also a bare card-terminal payment slip or payment confirmation that shows only a total with no product lines, from any shop or provider.
- "amazon"  -- An online order or shop invoice: from Amazon (says "amazon.com", "Order Summary", "Order #:", "Items ordered", "Grand Total") or any other shop, web store, pharmacy or drugstore (an order confirmation email, a webshop invoice, a store till receipt listing products, e.g. Walgreens or CVS). It must list the products bought. Proof of an out-of-pocket purchase of products that may include HSA/FSA-eligible health items. A payment for a medical *service* from a provider is a "receipt", not this.
- "unknown" -- Cannot determine.

Respond with ONLY this JSON: {"type": "eob"} or {"type": "receipt"} or {"type": "amazon"} or {"type": "unknown"}.
"""

EOB_PROMPT = """Extract HSA-relevant line items from this health-insurance Explanation of Benefits (EOB).
It may come from any insurer (Aetna, Blue Cross, UnitedHealthcare, Cigna, Kaiser, etc.).

Return ONLY JSON in this exact shape:
{
  "document_number": "the invoice / receipt / order / claim / transaction number printed on the document (NOT an account, member, patient or customer number), or null",
  "short_description": "1-3 lowercase hyphenated words (e.g. lab-work, therapy, office-visit, genetic-testing, invisalign)",
  "items": [
    {
      "date": "M/D/YY -- the SERVICE date (e.g. '1/31/24'), NOT the statement date",
      "patient": "the patient / member name. Usually 'Member:' at top.",
      "provider": "the MEDICAL provider's name from 'Provider: X' in the claim header. Use empty string if not listed.",
      "service_description": "short human description (e.g. 'OFFICE VISIT 99214', 'ANTIBODY 86787')",
      "patient_responsibility": "decimal string, no $ or commas (e.g. '80.76'). MUST be > 0 -- skip lines that are 0.",
      "claim_id": "the insurer's claim ID / claim number (e.g. Aetna's look like 'ECTYB1HR900'). Empty string if not shown."
    }
  ]
}

## CRITICAL: patient_responsibility is what the MEMBER owes, not what the plan paid

Insurers label this column differently: "Your share", "You owe", "Your responsibility",
"Patient responsibility", "Member responsibility", "What you owe", "Amount you owe".
Find that column (or the claim's total for it) and use it. NEVER use "Amount billed",
"Allowed amount", "Member rate", "Discount", or "Plan paid / Plan's share".
It is normally deductible + copay + coinsurance + not-covered amounts.

## Aetna layout (the worked examples below use it)

Each Aetna claim's table has 9 columns: A=Amount billed, B=Member rate, C=Pending/not payable, D=Applied to deductible, E=Your copay, F=Amount remaining, G=Plan's share, H=Your coinsurance, I=YOUR SHARE.

Your share (col I) = C + D + E + H. THAT is patient_responsibility.

In the PDF text the numbers on a service line run together and some columns are blank. To find Your share, USE THE CLAIM TOTALS line at the bottom of the claim -- it ALWAYS ends with "$X.XX" which is the total Your share for that claim. Then back out per-line values: every per-line "Your share" must sum to the claim total.

### Worked example 1 (claim total Your share = $12.00)

```
HEMO/PLATELET CNT-AUTOMATED 85027 on 1/31/24    36.00 36.00 36.00 (100%)
ASSAY THYROID STIM HORMONE 84443 on 1/31/24    111.00 105.34 105.34 105.34 (100%)
COLLECTION OF VENOUS BLOOD 36415 on 1/31/24    15.00 12.00 12.00 12.00
Totals: 162.00 117.34 12.00 0.00 141.34 141.34 0.00 $12.00
```

Read it as:
- 85027: A=36, B=36, G=36 with "(100%)" annotation → plan paid 100%, your share = 0 → SKIP.
- 84443: A=111, B=105.34, F=105.34, G=105.34 with "(100%)" → plan paid 100%, your share = 0 → SKIP.
- 36415: A=15, B=12, C=12, I=12 (matches the $12 total) → patient_responsibility = "12.00".

### Worked example 2 (claim total Your share = $475.57)

```
ANTIBODY 86787 on 1/31/24            88.00 80.76 80.76 80.76
ANTIBODY 86765 on 1/31/24            96.00 80.76 80.76 80.76
MEDICAL SERVICES 86762 on 1/31/24   105.00 90.23 90.23 90.23
ANTIBODY 86735 on 1/31/24            96.00 81.82 81.82 81.82
VITAMIN D, 25 HYDROXY 82306 on 1/31/24    142.00 142.00 142.00
Totals: 527.00 333.57 475.57 0.00 0.00 $475.57
```

Each per-line "Your share" is the LAST number on the line. 80.76 + 80.76 + 90.23 + 81.82 + 142.00 = 475.57 ✓ matches Totals.
So: 5 items with patient_responsibility "80.76", "80.76", "90.23", "81.82", "142.00".

### Worked example 3 (claim total = $379.00)

```
OFFICE VISIT 99214 on 1/31/24    379.00 379.00 379.00
Totals: 379.00 379.00 0.00 0.00 $379.00
```

Only one service line. Last number = 379.00 = the total. patient_responsibility = "379.00".

### Worked example 4 -- PLAN PAID 100%, your share $0 (SKIP EVERYTHING)

```
CHIROPRACTIC 65.00 31.20 31.20 31.20 (100%)
MANIPULATION 98940
75.00 31.20 10.00 0.00 0.00 31.20 31.20 0.00 $0.00
Totals: ... $0.00
```

The repeated 31.20 values are the Member rate / Applied-to-deductible / **Plan's** share -- NOT your share. The line is annotated "(100%)" and the claim's final amount is **$0.00**. The plan paid everything; your share is 0 → **SKIP. Do NOT output 31.20.** This is the #1 mistake to avoid: never mistake the member-rate/plan's-share column for your share.

## General rules (any insurer)

- Process EVERY claim in the document. Each claim has its own "Claim for ... Claim ID: ..." header. Do not stop after one claim.
- **Your share is the FINAL "$X.XX" amount on the claim's Totals line (or the last number on a service line). If that final amount is $0.00, or the line is annotated "(100%)", the plan paid in full → SKIP the line. NEVER substitute the member-rate or plan's-share column (the repeated middle numbers) for a $0 your-share.**
- If the claim has a totals line for the member's share (Aetna: starts with "Totals:"), it is authoritative for the total Your share. The per-line values must sum to it.
- **CONSISTENCY CHECK: if the document has an overall summary of what you owe (Aetna: "Total: $<plan share> $<your share>"), the sum of every patient_responsibility you output MUST NOT exceed that document Your-share figure. If it would, you have wrongly included a plan-paid line -- remove it.**
- patient and provider MUST be distinct names.
- SKIP totals, subtotals, balances, payment-summary rows, and benefit-balance rows. Only emit one item per individual service line.
"""

RECEIPT_PROMPT = """Extract paid line items from this provider payment receipt.

Return ONLY JSON in this exact shape:
{
  "currency": "ISO 4217 code of the amounts on this document, e.g. USD, EUR, GBP",
  "document_number": "the invoice / receipt / order / claim / transaction number printed on the document (NOT an account, member, patient or customer number), or null",
  "short_description": "1-3 lowercase hyphenated words describing the visit (e.g. lab-work, therapy, genetic-testing)",
  "items": [
    {
      "service_date": "M/D/YY -- the date of service (DOS)",
      "patient": "the patient's name (e.g. 'JANE DOE'), if visible. Empty string if not.",
      "provider": "the MEDICAL provider's organization name (e.g. 'PREVENTIONGENETICS LLC'). NOT the patient.",
      "service_description": "short human description of the charge",
      "patient_portion": "decimal string of what the patient was owed for this line",
      "paid_amount": "decimal string of what was actually paid on this line (may be less than patient_portion if partial payment)",
      "payment_date": "M/D/YY of the payment",
      "payment_method": "e.g. 'VISA **1234', 'CHECK', or empty"
    }
  ]
}

Rules:
- patient and provider MUST be distinct. Do NOT put the same name in both.
- One item per charge line.
- If a charge had no payment in this receipt (paid_amount == 0), skip it.
- Do not include refunds or zero-dollar lines.
- A payment receipt that pays a balance with one payment is ONE item, even when it lists that \
payment split across several allocation lines of the same account or visit: paid_amount = the total \
paid, patient_portion = the balance it paid. Never repeat a balance or total on several items; the \
items' paid_amount values must add up to the document's total paid.
- patient_portion is what the patient owed for the line after insurance payments and adjustments.
- Dates on documents from outside the US (euros, Dutch/European text) are written day-first: \
"01/09/2021" there is 1 September 2021, so output "9/1/21". Always output M/D/YY.
"""


def classify(client, text: str, pdf: Path | None = None) -> str:
    return claude_json(client, CLASSIFY_PROMPT, text, pdf).get("type", "unknown")


def extract_eob(client, text: str, pdf: Path | None = None) -> dict:
    return claude_json(client, EOB_PROMPT, text, pdf)


# Aetna EOBs carry an authoritative document-summary line
# "Total: $<plan share> $<your share>". Other insurers' EOBs usually don't match
# this pattern, in which case the check is skipped (returns None). A PDF can bundle several EOBs, so sum
# every such line's Your-share value. This is ground truth for how much the
# member actually owes -- used to catch over-extraction (plan-paid lines that
# Claude wrongly counted as patient responsibility).
EOB_DOC_TOTAL_RE = re.compile(r"(?<!s)Total:\s*\$([\d,]+\.\d{2})\s+\$([\d,]+\.\d{2})")


def eob_document_your_share(text: str) -> float | None:
    """Sum the Your-share column of every 'Total: $plan $your' summary line.
    Returns None if no such line is present (can't verify)."""
    matches = EOB_DOC_TOTAL_RE.findall(text)
    if not matches:
        return None
    return round(sum(float(your.replace(",", "")) for _plan, your in matches), 2)


def extract_receipt(client, text: str, pdf: Path | None = None) -> dict:
    return claude_json(client, RECEIPT_PROMPT, text, pdf)


# ---------- foreign-currency receipts -> USD ----------
# Receipts and orders paid in another currency (e.g. euros in the Netherlands)
# are converted to USD so the sheet totals add up. The rate is the European
# Central Bank's reference rate for the payment date, fetched from Frankfurter
# (a free, keyless API; only the date and currency codes are sent) and cached in
# fx_rates.json. The original amount and the rate go in the row's Notes.
FX_API = "https://api.frankfurter.app"
FX_CACHE_PATH = Path(__file__).with_name("fx_rates.json")
CURRENCY_SYMBOLS = {"USD": "$", "EUR": "€", "GBP": "£", "CHF": "CHF ", "CAD": "CA$"}


def money(amount: float, currency: str = "USD") -> str:
    return f"{CURRENCY_SYMBOLS.get(currency, currency + ' ')}{amount:,.2f}"


def detect_currency(model_value, text: str) -> str:
    """The model's ISO code when it gave one, else a symbol in the text, else USD."""
    c = str(model_value or "").strip().upper()
    if re.fullmatch(r"[A-Z]{3}", c):
        return c
    if "€" in text:
        return "EUR"
    if "£" in text:
        return "GBP"
    return "USD"


def fx_rate_to_usd(currency: str, on: datetime) -> tuple[float, str]:
    """(USD per 1 unit of `currency`, date of the rate used). For a weekend or
    holiday the ECB has no rate; Frankfurter returns the previous business day's
    and says which date that was. Raises if the rate can't be fetched, so a
    foreign amount is never written to the sheet as if it were dollars."""
    cache = json.loads(FX_CACHE_PATH.read_text()) if FX_CACHE_PATH.exists() else {}
    k = f"{currency}:{on:%Y-%m-%d}"
    if k not in cache:
        r = requests.get(f"{FX_API}/{on:%Y-%m-%d}", params={"from": currency, "to": "USD"},
                         timeout=20)
        r.raise_for_status()
        j = r.json()
        cache[k] = {"rate": float(j["rates"]["USD"]), "date": j["date"]}
        FX_CACHE_PATH.write_text(json.dumps(cache, indent=2, sort_keys=True))
    return cache[k]["rate"], cache[k]["date"]


def fx_note(currency: str, original: float, rate: float, rate_date: str) -> str:
    return (f"Converted from {money(original, currency)} {currency} at "
            f"{rate:.4f} USD/{currency} (ECB reference rate for {rate_date}); "
            f"the card statement may differ slightly")


def convert_receipt_items(items: list, currency: str) -> None:
    """Convert each receipt line's amounts to USD in place, at the rate for its
    payment date (or service date), and record the conversion in fx_note."""
    for it in items:
        d = parse_date(it.get("payment_date", "")) or parse_date(it.get("service_date", ""))
        if d is None:
            raise ValueError(f"no date to look up the {currency} exchange rate for a receipt line")
        rate, rate_date = fx_rate_to_usd(currency, d)
        paid = _num(it.get("paid_amount", "")) or 0.0
        owed = _num(it.get("patient_portion", ""))
        it["paid_amount"] = f"{paid * rate:.2f}"
        if owed is not None:
            it["patient_portion"] = f"{owed * rate:.2f}"
        note = fx_note(currency, paid, rate, rate_date)
        if owed is not None and abs(owed - paid) > 0.005:
            note += f"; owed was {money(owed, currency)}"
        it["fx_note"] = note


def convert_order(order: dict) -> None:
    """Convert an online order's eligible amounts to USD in place."""
    cur = order.get("currency", "USD")
    if cur == "USD":
        return
    rate, rate_date = fx_rate_to_usd(cur, parse_date(order["date"]))
    order["fx_note"] = fx_note(cur, order["amount"], rate, rate_date)
    for it in order["items"]:
        it["amount"] = round(it["amount"] * rate, 2)
    order["amount"] = round(sum(i["amount"] for i in order["items"]), 2)
    order["currency"] = "USD"


# ---------- Amazon HSA/FSA order invoices ----------
# Category vocabulary reused across runs so the Notes column stays consistent.
AMAZON_CATEGORIES = [
    "Sunscreen (SPF 15+)", "OTC pain / fever relief", "Family planning",
    "Acne treatment", "Epsom salt", "Nasal / allergy relief",
    "Diaper rash / skin protectant", "Menstrual products",
    "First aid / bandages", "Pregnancy / ovulation tests",
    "Cough / sore throat relief", "Health test strips",
    "Skin protectant (witch hazel)", "PPE face masks", "Breastfeeding",
    "Feminine care", "Antiseptic cream", "Compression socks",
    "Motion sickness", "Dry eye compress", "Denture care", "Orthotic inserts",
    "Hot/cold therapy", "Heating pad", "Pill organizer", "Braces / supports",
    "Postpartum care", "Digestive OTC", "Humidifier (may need LMN)",
    "Hand sanitizer", "Ear care", "Eye drops",
]

AMAZON_PROMPT = """You are auditing an Amazon order summary to find items eligible for reimbursement \
from a US Health Savings Account (HSA) or Flexible Spending Account (FSA).

Eligibility rule (post-CARES Act): over-the-counter medicines and drugs, menstrual care \
products, and general medical supplies/equipment qualify WITHOUT a prescription. Judge each \
item on its own medical merit -- Amazon's own "FSA or HSA eligible" line is often incomplete, \
so do not rely on it. Typical eligible categories: OTC pain/fever/cough/cold/allergy relief, \
acne treatment, first aid, bandages, antiseptics, sunscreen SPF 15+, thermometers, \
blood-pressure/health test strips, at-home medical diagnostic test kits (COVID, allergy, \
cholesterol, etc.), contact-lens/eye-drop care, pregnancy/ovulation tests, \
menstrual products, family planning (condoms), diaper rash and skin protectants, Epsom salt \
for soaking, compression socks, braces/supports, heating pads, hot/cold packs, breastfeeding \
supplies, denture care, hand sanitizer, PPE face masks.

Store till receipts (Walgreens, CVS, Target...) abbreviate product names: decode them \
before judging (e.g. "H/MARK CARD" is a Hallmark greeting card, "WALG" is Walgreens' store \
brand). Many print an "FSA" marker next to eligible lines and a "TOTAL FSA ITEMS" line: an item \
without the marker is NOT eligible unless it is unmistakably medical.

NOT eligible: general groceries, greeting cards, gift wrap, food/supplements/vitamins with no medical claim, cosmetics \
and beauty items that are not treatments, toiletries (shampoo, general soap, toothpaste), \
electronics, household goods, clothing, toys. A dual-use item that may need a Letter of \
Medical Necessity (e.g. a humidifier) IS eligible -- append " (may need LMN)" to its category.

Prefer these existing category labels when one fits; otherwise coin a short one in the same \
style:
%s

Return ONLY JSON in exactly this shape:
{
  "seller": "<the shop the order was placed with, as a short name: e.g. Amazon, bol.com, Test My Allergy>",
  "currency": "ISO 4217 code of the amounts on this document, e.g. USD, EUR, GBP",
  "document_number": "the invoice / receipt / order / claim / transaction number printed on the document (NOT an account, member, patient or customer number), or null",
  "order_date": "M/D/YY the order or purchase was made, as printed (null if none)",
  "subtotal": <number, the items subtotal before discounts/tax, or null>,
  "tax": <number, sales tax / VAT charged, or null>,
  "total": <number, the final amount paid for the whole order, or null>,
  "short_description": "1-3 lowercase hyphenated words summarizing the eligible items (e.g. sunscreen, acne-treatment, first-aid, otc-meds)",
  "items": [
    {"product": "<full product name as printed>", "price": <number, the printed line price BEFORE any order-level discount, coupon, \
shipping or tax; the line prices add up to the order's subtotal>,
     "eligible": <true|false>, "category": "<category if eligible, else null>"}
  ]
}
No commentary. Include every item in the order, eligible or not. Dates on documents from \
outside the US are day-first ("01/09/2021" there is 1 September 2021 -> "9/1/21").
""" % "\n".join("- " + c for c in AMAZON_CATEGORIES)

# Amazon (and other online-order) invoices come in several layouts: the current
# "Order Summary" page, the older "Final Details for Order #..." print page, and
# non-Amazon shop emails that the classifier also routes here. Each field is
# read by trying a list of patterns in order (case-insensitive, flexible
# spacing); the first match wins. Add a pattern here when a new layout appears.
# "$1,234.56" or European "€ 1.234,56".
_MONEY = r"-?[$€]?\s*(\d[\d.,]*[.,]\d{2})(?!\d)"
_I = re.IGNORECASE

AMZ_SUBTOTAL_RES = [re.compile(r"Item\(s\)\s*Subtotal:?\s*" + _MONEY, _I),
                    re.compile(r"(?<![\w(])Sub\s?tota(?:l|al):?\s*" + _MONEY, _I)]
AMZ_TAX_RES = [re.compile(r"Estimated\s+tax\s+to\s+be\s+collected:?\s*" + _MONEY, _I),
               re.compile(r"(?:Sales\s+)?Tax(?:\s+collected)?:\s*" + _MONEY, _I)]
AMZ_TBT_RES = [re.compile(r"Total\s+before\s+tax:?\s*" + _MONEY, _I)]
AMZ_GRAND_RES = [re.compile(r"Grand\s+Total:?\s*" + _MONEY, _I),
                 re.compile(r"Order\s+Total:?\s*" + _MONEY, _I),
                 re.compile(r"Totaalbedrag:?\s*" + _MONEY, _I),
                 re.compile(r"(?<![\w(])Tota(?:l|al):\s*" + _MONEY, _I)]
AMZ_ORDERID_RES = [re.compile(r"Order\s*#:?\s*(\d{3}-\d{7}-\d{7})", _I),
                   re.compile(r"order\s+number:?\s*(\d{3}-\d{7}-\d{7})", _I),
                   re.compile(r"Bestelnummer:?\s*(\d+)", _I),
                   re.compile(r"orderID=(\d{3}-\d{7}-\d{7})", _I),
                   re.compile(r"Order\s*(?:#|number|no\.?)?\s*(?:is)?:?\s*((?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,})", _I)]

# A date written the ways these invoices write it: "April 21, 2024",
# "Apr 21 2024", "21 April 2024", "4/21/2024", "2024-04-21".
_DATE = (r"(?:[A-Za-z]{3,9}\.?\s+\d{1,2},?\s+\d{4}"
         r"|\d{1,2}\s+[A-Za-z]{3,9},?\s+\d{4}"
         r"|\d{1,2}/\d{1,2}/\d{2,4}"
         r"|\d{4}-\d{2}-\d{2})")
# Labelled order dates, most trustworthy first. Ship / charge dates and the
# email's own sent date are later fallbacks: usually the same day or the next.
AMZ_ORDER_DATE_RES = [re.compile(r"Order\s+placed:?\s*(?:on\s+)?(" + _DATE + ")", _I),
                      re.compile(r"(?:Order\s+date|Date\s+ordered|Ordered\s+on|Order\s+Date/Time|Aankoopdatum|Besteldatum):?\s*(" + _DATE + ")", _I),
                      re.compile(r"Shipped\s+on:?\s*(" + _DATE + ")", _I),
                      re.compile(r"Credit\s+Card\s+transactions.*?:\s*(" + _DATE + r")\s*:", _I),
                      re.compile(r"(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*,\s*(" + _DATE + r")\s+at\s", _I)]


def _first_match(res, text: str):
    for r in res:
        m = r.search(text)
        if m:
            return m.group(1)
    return None


def _amz_money(s: str) -> float | None:
    """'1,234.56' -> 1234.56; European '1.234,56' -> 1234.56."""
    try:
        s = s.replace("$", "").replace("€", "").strip()
        if re.search(r",\d{2}$", s):
            s = s.replace(".", "").replace(",", ".")
        return float(s.replace(",", ""))
    except (ValueError, AttributeError):
        return None


def _filename_date(filename: str):
    """Date at the start of a file name: '2024-04-21_...' or '20240421 ...'."""
    m = re.match(r"(\d{4})-?(\d{2})-?(\d{2})(?!\d)", filename)
    if not m:
        return None
    try:
        return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def parse_amazon_meta(text: str, filename: str) -> dict:
    """Deterministically read the money/id/date fields the amount math depends on.
    Item names + eligibility are left to Claude; these summary lines are single
    and reliable, so regex is safer than the model for them."""
    meta: dict = {}
    meta["order_id"] = _first_match(AMZ_ORDERID_RES, text)
    meta["order_date_source"] = None

    # The canonical filename (YYYY-MM-DD_<order-id>.pdf) is the order date of
    # record and takes priority; the PDF "Order placed:" line can drift a day
    # (order-history vs. ship timezone).
    fm = re.match(r"(\d{4}-\d{2}-\d{2})_([\d-]+)\.pdf$", filename)
    if fm:
        meta["order_date"] = fm.group(1)
        meta["order_date_source"] = "filename"
        meta["order_id"] = meta["order_id"] or fm.group(2)
    else:
        for r in AMZ_ORDER_DATE_RES:
            m = r.search(text)
            d = parse_date(m.group(1)) if m else None
            if d:
                meta["order_date"] = d.strftime("%Y-%m-%d")
                meta["order_date_source"] = "text"
                break
        else:
            # Last resort: a date the user put at the start of the file name.
            d = _filename_date(filename)
            if d:
                meta["order_date"] = d.strftime("%Y-%m-%d")
                meta["order_date_source"] = "filename prefix"

    meta["currency"] = "EUR" if "€" in text else "USD"
    meta["subtotal"] = _amz_money(_first_match(AMZ_SUBTOTAL_RES, text))
    meta["tax"] = _amz_money(_first_match(AMZ_TAX_RES, text)) or 0.0
    meta["total_before_tax"] = _amz_money(_first_match(AMZ_TBT_RES, text))
    grand = _amz_money(_first_match(AMZ_GRAND_RES, text))
    # Shops without a "Total before tax" line (discounts applied straight to the
    # total) still need a post-discount base: derive it from the grand total.
    if meta["total_before_tax"] is None and grand is not None:
        meta["total_before_tax"] = round(grand - meta["tax"], 2)
    return meta


def extract_amazon_order(client, text: str, filename: str, pdf: Path | None = None) -> dict | None:
    """Return one order-level dict of the HSA/FSA-eligible portion, or None if
    the order date/id can't be read. Amounts are prorated: each eligible item
    takes its share of (total_before_tax + tax) by pre-discount list price, so
    Subscribe & Save / promo discounts and sales tax land correctly and any
    gift-card *payment* is ignored (a gift card is not a discount)."""
    meta = parse_amazon_meta(text, filename)
    data = claude_json(client, AMAZON_PROMPT, text, pdf)

    # Order date: a labelled date read from the text (or the canonical file
    # name) wins; the model's reading beats a mere file-name prefix guess.
    model_date = parse_date(str(data.get("order_date") or ""))
    if model_date and meta.get("order_date_source") in (None, "filename prefix"):
        meta["order_date"] = model_date.strftime("%Y-%m-%d")
    if not meta.get("order_date"):
        return None

    # Totals: the regex values are trusted unless they contradict the items
    # (a subtotal smaller than the item prices means the text layer is garbled,
    # e.g. a bad OCR of a till receipt) or are missing; then use the model's.
    items_sum = sum(p for p in (_num(it.get("price")) for it in data.get("items", [])) if p)
    m_sub, m_tax, m_tot = (_num(data.get(k)) for k in ("subtotal", "tax", "total"))
    regex_ok = meta.get("subtotal") is not None and meta["subtotal"] >= items_sum - 0.01
    if not regex_ok and (m_sub or m_tot):
        meta["subtotal"] = m_sub
        meta["tax"] = m_tax or 0.0
        meta["total_before_tax"] = round(m_tot - (m_tax or 0.0), 2) if m_tot else None
    # No "Subtotal" line (some non-Amazon shops): the printed item prices are
    # the pre-discount subtotal, so proration still splits the total correctly.
    subtotal = meta.get("subtotal") or items_sum or 0.0
    tax = meta.get("tax") or 0.0
    pre_giftcard_total = (meta.get("total_before_tax") or subtotal) + tax

    items = []
    for it in data.get("items", []):
        if not it.get("eligible"):
            continue
        price = _num(it.get("price"))
        if price is None:
            continue
        share = (price / subtotal) if subtotal else 1.0
        items.append({
            "product": str(it.get("product", "")).strip(),
            "category": str(it.get("category") or "Uncategorized").strip(),
            "amount": round(pre_giftcard_total * share, 2),
        })

    d = parse_date(meta["order_date"])
    return {
        "date": f"{d.month}/{d.day}/{d.strftime('%y')}" if d else meta["order_date"],
        "order_id": meta.get("order_id") or "",
        "document_number": meta.get("order_id") or data.get("document_number") or "",
        "seller": str(data.get("seller") or "Amazon").strip(),
        "currency": (meta.get("currency") if meta.get("currency") != "USD"
                     else detect_currency(data.get("currency"), text)),
        "short_description": data.get("short_description", "misc"),
        "items": items,
        "all_items": len(data.get("items", [])),  # incl. ineligible: 0 = nothing read
        "amount": round(sum(i["amount"] for i in items), 2),
    }


def amazon_sheet_row(order: dict, file_cell: str) -> list:
    """One sheet row for the eligible portion of an Amazon order, mapped onto the
    10-column schema: an out-of-pocket purchase is receipt-like -- owed == paid,
    paid on the order date, the invoice PDF is the Receipt Filename."""
    items = order["items"]
    cats = list(dict.fromkeys(i["category"] for i in items))  # unique, in order
    if len(items) == 1:
        desc = items[0]["product"][:180]
    else:
        desc = f"{order.get('seller') or 'Amazon'} HSA/FSA items ({len(items)}): " + ", ".join(cats)
    amt = f"{order['amount']:.2f}"
    seller = order.get("seller") or "Amazon"
    notes = (order["fx_note"] + " · " if order.get("fx_note") else "") + \
        f"{seller} order " + (order.get("document_number") or order["order_id"]) + " · " + "; ".join(
        f"{i['product']} — ${i['amount']:.2f} ({i['category']})" for i in items
    )
    return [
        order["date"],        # Date
        default_patient(),   # Patient
        seller,               # Provider
        desc,                 # Service Description
        amt,                  # Patient Responsibility (owed)
        amt,                  # Paid Amount (paid at purchase)
        "",                   # EOB File
        file_cell,            # Receipt Filename (the invoice PDF)
        order["date"],        # Payment Date
        notes,                # Notes
    ]


# ---------- Google Sheets ----------
def google_creds():
    """Load (and refresh / re-auth) Google OAuth creds for all required scopes."""
    creds_path = PROJECT_DIR / "credentials.json"
    token_path = PROJECT_DIR / "token.json"
    if not creds_path.exists():
        sys.exit(
            "Missing credentials.json. Download a Desktop-app OAuth client from "
            "Google Cloud Console > APIs & Services > Credentials, then save here:\n"
            f"  {creds_path}"
        )
    creds = None
    if token_path.exists():
        try:
            creds = Credentials.from_authorized_user_file(str(token_path), SCOPES)
        except Exception:
            creds = None
    # If scopes changed, the stored token's scopes won't satisfy SCOPES — force re-auth.
    needs_reauth = (
        not creds
        or not creds.valid
        or (creds.scopes and set(SCOPES) - set(creds.scopes))
    )
    if needs_reauth:
        refreshed = False
        if creds and creds.expired and creds.refresh_token and not (set(SCOPES) - set(creds.scopes or [])):
            try:
                creds.refresh(Request())
                refreshed = True
            except RefreshError:
                # Revoked or expired refresh token (Google expires them after 7
                # days for OAuth apps in "Testing" mode): sign in again.
                CONSOLE.print("[yellow]Saved Google sign-in has expired — opening the browser "
                              "to sign in again.[/yellow]")
        if not refreshed:
            flow = InstalledAppFlow.from_client_secrets_file(str(creds_path), SCOPES)
            creds = flow.run_local_server(port=0)
        token_path.write_text(creds.to_json())
    return creds


def gspread_client():
    return gspread.authorize(google_creds())


def open_sheet(gc):
    sh = gc.open_by_key(cfg("SPREADSHEET_ID"))
    name = os.environ.get("SHEET_NAME", "").strip() or "HSA"
    try:
        return sh.worksheet(name)
    except gspread.WorksheetNotFound:
        # fall back to first sheet (preserves old behavior)
        return sh.sheet1


def ensure_headers(ws) -> None:
    """Force-write the canonical header row to A1:J1."""
    row1 = ws.row_values(1)
    if row1 == SHEET_HEADERS:
        return
    if row1 == LEGACY_HEADERS:
        CONSOLE.print(
            "[yellow]Sheet has legacy 4-column headers. Run "
            "`python hsa.py migrate` to shift existing data into the new layout.[/yellow]"
        )
        return
    # gspread 6.x prefers values-first signature
    ws.update(values=[SHEET_HEADERS], range_name=HEADER_RANGE)
    CONSOLE.print("[green]Wrote sheet headers.[/green]")


def next_empty_row(ws) -> int:
    """Return the first row after the last row with anything in it. (Counting
    column A alone let a row with a blank Date be overwritten by the next one.)"""
    return len(ws.get_all_values()) + 1


def ensure_rows(ws, last_row_needed: int) -> None:
    """Grow the sheet's grid so a write reaching last_row_needed fits. A write
    past the grid's row_count fails with a 400 'Range exceeds grid limits', so
    every append/update site calls this first. Adds headroom to avoid growing
    on every single row."""
    if ws.row_count < last_row_needed:
        ws.add_rows(last_row_needed - ws.row_count + 100)


def migrate_legacy_sheet(ws) -> None:
    """One-time: shift legacy 4-column rows into the new 10-column layout."""
    all_rows = ws.get_all_values()
    if not all_rows:
        CONSOLE.print("[yellow]Sheet is empty; writing fresh headers.[/yellow]")
        ws.update(values=[SHEET_HEADERS], range_name=HEADER_RANGE)
        return

    legacy_present = any(r[:4] == LEGACY_HEADERS for r in all_rows if len(r) >= 4)
    if not legacy_present and all_rows[0] == SHEET_HEADERS:
        CONSOLE.print("[green]Sheet already migrated. Nothing to do.[/green]")
        return

    new_rows = [SHEET_HEADERS]
    skipped = 0
    for r in all_rows:
        r = (r + [""] * 4)[:max(len(r), 4)]
        if r[:4] == LEGACY_HEADERS:
            continue
        if all(not c.strip() for c in r[:4]):
            skipped += 1
            continue
        date, expense_reason, amount, file_name = r[0], r[1], r[2], r[3]
        # legacy -> new (10 cols): date, patient="", provider="", desc=expense_reason,
        # owe=amount, paid="", eob=file_name, receipt_filename="", pay_date="", notes=""
        new_rows.append([date, "", "", expense_reason, amount, "", file_name, "", "", ""])

    CONSOLE.print(f"Migrating {len(new_rows) - 1} data rows ({skipped} blank rows dropped).")
    if not Confirm.ask("This will REWRITE the entire sheet. Proceed?", default=False):
        return
    ws.clear()
    ws.update(values=new_rows, range_name="A1", value_input_option="USER_ENTERED")
    CONSOLE.print("[green]Migration complete.[/green]")


# ---------- totals / summary block ----------
def data_extent(ws) -> int:
    """1-indexed row number of the last data row.

    Data rows are contiguous from row 2 and always carry a Date in column A;
    the totals block below deliberately leaves column A blank. So the height of
    column A equals the last data row, and anything below it is summary/scratch.
    """
    return len(ws.col_values(1))


def clear_totals(ws) -> None:
    """Wipe any existing summary block (and the blank separator) below the data,
    so the data region stays contiguous for appends."""
    last = data_extent(ws)
    if last < 1:
        return
    end = max(ws.row_count, last + 1)
    ws.batch_clear([f"A{last + 1}:{NOTES_COL}{end}"])


def write_totals(ws) -> None:
    """(Re)write a summary block below the data: a per-year breakdown plus a
    grand total of Patient Responsibility (owed) and Paid Amount (spent).

    Uses live formulas so the totals stay correct if cells are edited by hand.
    Call clear_totals(ws) before appending new data, and this after."""
    last = data_extent(ws)
    if last < 2:
        CONSOLE.print("[yellow]No data rows to total.[/yellow]")
        return

    values = ws.get_all_values()
    years = set()
    for row in values[1:last]:  # skip header row
        d = parse_date(row[0]) if row else None
        if d:
            years.add(d.year)
    years = sorted(years)

    owe_rng, paid_rng, date_rng = f"E2:E{last}", f"F2:F{last}", f"A2:A{last}"

    def year_sumifs(rng: str, y: int) -> str:
        return (f'=SUMIFS({rng},{date_rng},">="&DATE({y},1,1),'
                f'{date_rng},"<="&DATE({y},12,31))')

    pad = ["", "", "", ""]  # EOB File, Receipt Filename, Payment Date, Notes
    block = [["", "", "", "── Totals ──", "Owed", "Spent", *pad]]
    for y in years:
        block.append(["", "", "", f"Year {y}",
                      year_sumifs(owe_rng, y), year_sumifs(paid_rng, y), *pad])
    block.append(["", "", "", "All years",
                  f"=SUM({owe_rng})", f"=SUM({paid_rng})", *pad])

    start = last + 2  # leave one blank separator row below the data
    end = start + len(block) - 1
    ensure_rows(ws, end)
    ws.update(values=block, range_name=f"A{start}:{NOTES_COL}{end}",
              value_input_option="USER_ENTERED")
    try:  # bold the labels + numbers; non-fatal if the format call fails
        ws.format(f"D{start}:F{end}", {"textFormat": {"bold": True}})
    except Exception:
        pass
    CONSOLE.print(f"[green]Totals updated ({len(years)} year(s)).[/green]")


# ---------- canonical filename ----------
SLUG_RE = re.compile(r"[^a-z0-9-]+")


def slugify(s: str) -> str:
    s = (s or "").lower().strip()
    s = re.sub(r"\s+", "-", s)
    s = SLUG_RE.sub("", s)
    s = re.sub(r"-{2,}", "-", s).strip("-")
    return s or "misc"


_NL_MONTHS = {"januari": "January", "februari": "February", "maart": "March",
              "april": "April", "mei": "May", "juni": "June", "juli": "July",
              "augustus": "August", "september": "September", "oktober": "October",
              "november": "November", "december": "December"}


def parse_date(s: str):
    s = re.sub(r"\s+", " ", (s or "").strip())
    s = re.sub(r"[ T]\d{1,2}:\d{2}(:\d{2})?.*$", "", s)  # drop a time: "2025-04-11 14:37:55"
    s = re.sub(r"[A-Za-z]+", lambda m: _NL_MONTHS.get(m.group(0).lower(), m.group(0)), s)
    s = re.sub(r"^([A-Za-z]{3})[a-z]*\.? ", r"\1 ", s) if re.match(r"[A-Za-z]", s) else s
    s = re.sub(r"(\d),? (\d{4})$", r"\1, \2", s)  # "Apr 21 2024" -> "Apr 21, 2024"
    for fmt in ("%m/%d/%y", "%m/%d/%Y", "%Y-%m-%d", "%m-%d-%y", "%m-%d-%Y",
                "%B %d, %Y", "%b %d, %Y", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def canonical_path(items, doc_type, short_desc, hsa_root, date_key="date",
                   src_filename: str = "", assume_yes: bool = False):
    dates = [parse_date(it.get(date_key, "")) for it in items]
    dates = [d for d in dates if d]
    if not dates:
        # e.g. a payment confirmation that names no service date: file it under
        # the payment date instead.
        dates = [d for d in (parse_date(it.get("payment_date", "")) for it in items) if d]
    if dates:
        earliest = min(dates)
    else:
        # No dates extracted from items. Try src filename (e.g. 'statement dated 2023-10-05.pdf').
        guess = None
        m = re.search(r"(\d{4})-(\d{2})-(\d{2})", src_filename or "")
        if m:
            try:
                guess = datetime(int(m[1]), int(m[2]), int(m[3]))
            except ValueError:
                pass
        # ...or a compact prefix like '20240722 Quest Bloodwork.pdf'.
        guess = guess or _filename_date(src_filename or "")
        if guess is None and not assume_yes:
            ans = Prompt.ask(
                "[yellow]No service date found in document.[/yellow] "
                "Enter a date (YYYY-MM-DD) to use for filing, or [s]kip",
                default="s",
            )
            if ans.strip().lower() != "s":
                guess = parse_date(ans)
        if guess is None:
            CONSOLE.print(f"[yellow]Skipping {src_filename or 'file'} (no usable date).[/yellow]")
            return None
        earliest = guess
    year_folder = hsa_root / f"{earliest.year} HSA"
    fname = f"{earliest.strftime('%Y-%m-%d')}_{doc_type}_{slugify(short_desc)}.pdf"
    return year_folder / fname


def unique_path(p: Path) -> Path:
    if not p.exists():
        return p
    n = 2
    while True:
        candidate = p.with_name(f"{p.stem}_{n}{p.suffix}")
        if not candidate.exists():
            return candidate
        n += 1


# ---------- previews ----------
def _rel(p: Path) -> str:
    try:
        return str(p.relative_to(Path(cfg("HSA_ROOT", required=False) or "/")))
    except Exception:
        return str(p)


def show_eob_preview(items, src: Path, target: Path) -> None:
    t = Table(title=f"EOB: {src.name}  ->  {_rel(target)}")
    for col in ["Date", "Patient", "Provider", "Service", "Your share", "Claim ID"]:
        t.add_column(col)
    for it in items:
        t.add_row(
            it.get("date", ""),
            it.get("patient", ""),
            it.get("provider", ""),
            it.get("service_description", ""),
            f"${it.get('patient_responsibility', '')}",
            it.get("claim_id", ""),
        )
    CONSOLE.print(t)


def show_receipt_preview(items, src: Path, target: Path) -> None:
    t = Table(title=f"RECEIPT: {src.name}  ->  {_rel(target)}")
    for col in ["DOS", "Patient", "Provider", "Service", "Owed", "Paid", "Pay date", "Method"]:
        t.add_column(col)
    for it in items:
        t.add_row(
            it.get("service_date", ""),
            it.get("patient", ""),
            it.get("provider", ""),
            it.get("service_description", ""),
            f"${it.get('patient_portion', '')}",
            f"${it.get('paid_amount', '')}",
            it.get("payment_date", ""),
            it.get("payment_method", ""),
        )
    CONSOLE.print(t)
    for it in items:
        if it.get("fx_note"):
            CONSOLE.print(f"[cyan]{it.get('service_description', '')[:40]}: {it['fx_note']}.[/cyan]")


def show_amazon_preview(order, src: Path, target: Path) -> None:
    sym = "$"
    t = Table(title=f"{order.get('seller', 'Amazon').upper()}: {src.name}  ->  {_rel(target)}   "
                    f"[bold]{sym}{order['amount']:.2f}[/bold] eligible on {order['date']}")
    for col in ["Category", "Product", "Amount"]:
        t.add_column(col)
    for it in order["items"]:
        t.add_row(it["category"], it["product"][:60], f"{sym}{it['amount']:.2f}")
    CONSOLE.print(t)
    if order.get("fx_note"):
        CONSOLE.print(f"[cyan]{order['fx_note']}.[/cyan]")


# ---------- Drive file ID -> hyperlink ----------
def _drive_lookup_once(creds, name: str) -> str | None:
    from googleapiclient.discovery import build
    svc = build("drive", "v3", credentials=creds, cache_discovery=False)
    safe = name.replace("'", "\\'")
    resp = svc.files().list(
        q=f"name = '{safe}' and trashed = false",
        fields="files(id, name, modifiedTime)",
        orderBy="modifiedTime desc",
        pageSize=5,
    ).execute()
    files = resp.get("files", [])
    return files[0]["id"] if files else None


def drive_file_id(creds, path: Path, retries: int = 6, delay: float = 3.0) -> str | None:
    """Look up the Drive file ID for a locally-synced path. Retries with delay
    because the Google Drive desktop client can take a few seconds to sync a
    rename/move up to Google's servers before the file appears via the API."""
    try:
        from googleapiclient.discovery import build  # noqa: F401
    except ImportError:
        return None
    import time
    for attempt in range(retries):
        try:
            fid = _drive_lookup_once(creds, path.name)
            if fid:
                return fid
        except Exception as e:
            CONSOLE.print(f"[yellow]Drive lookup error for {path.name} (attempt {attempt+1}): {e}[/yellow]")
            return None
        if attempt < retries - 1:
            time.sleep(delay)
    CONSOLE.print(f"[yellow]Drive lookup: {path.name} not found after {retries} attempts.[/yellow]")
    return None


def hyperlink_formula(file_id: str, name: str) -> str:
    safe = name.replace('"', '""')
    return f'=HYPERLINK("https://drive.google.com/file/d/{file_id}/view", "{safe}")'


def file_cell_value(creds, target_path: Path) -> str:
    """Build a =HYPERLINK formula if we can find the Drive file ID; otherwise plain filename."""
    fid = drive_file_id(creds, target_path)
    if fid:
        return hyperlink_formula(fid, target_path.name)
    return target_path.name


# ---------- sheet writes ----------
def append_eob_rows(ws, items, file_cell: str) -> None:
    rows = [[
        it.get("date", ""),
        it.get("patient", ""),
        it.get("provider", ""),
        it.get("service_description", ""),
        it.get("patient_responsibility", ""),
        "",          # Paid Amount
        file_cell,   # EOB File (hyperlink or plain)
        "",          # Receipt Filename
        "",          # Payment Date
        "",          # Notes
    ] for it in items]
    if not rows:
        return
    start_row = with_retries(next_empty_row, ws)
    end_row = start_row + len(rows) - 1
    with_retries(ensure_rows, ws, end_row)
    with_retries(
        ws.update,
        values=rows,
        range_name=f"A{start_row}:{NOTES_COL}{end_row}",
        value_input_option="USER_ENTERED",
    )


def append_amazon_rows(ws, order, file_cell: str) -> None:
    """Append a single order-level row for an Amazon HSA/FSA purchase."""
    row = amazon_sheet_row(order, file_cell)
    start_row = with_retries(next_empty_row, ws)
    with_retries(ensure_rows, ws, start_row)
    with_retries(
        ws.update,
        values=[row],
        range_name=f"A{start_row}:{NOTES_COL}{start_row}",
        value_input_option="USER_ENTERED",
    )


def _num(s: str) -> float | None:
    try:
        return float(str(s).replace("$", "").replace(",", "").strip())
    except (ValueError, AttributeError):
        return None


def find_eob_match(all_rows, item):
    """Return list[(row_num, row_values)] sorted best->worst.
    Column indices (0-based): 0=Date 1=Patient 2=Provider 3=Service 4=PatResp
    5=Paid 6=EOBFile 7=ReceiptFilename 8=PaymentDate 9=Notes
    """
    candidates = []
    item_date = parse_date(item.get("service_date", ""))
    item_amt = _num(item.get("patient_portion", ""))
    item_provider = (item.get("provider", "") or "").lower()
    if item_date is None or item_amt is None:
        return []
    for i, row in enumerate(all_rows[1:], start=2):
        row = (row + [""] * NUM_COLS)[:NUM_COLS]
        if row[7].strip():  # already has a Receipt Filename
            continue
        row_date = parse_date(row[0])
        if not row_date or abs((row_date - item_date).days) > 3:
            continue
        row_amt = _num(row[4])  # Patient Responsibility
        if row_amt is None or abs(row_amt - item_amt) > 0.02:
            continue
        row_provider = (row[2] or "").lower()
        prov_score = fuzz.partial_ratio(item_provider, row_provider) if item_provider and row_provider else 100
        candidates.append((prov_score, i, row))
    candidates.sort(key=lambda x: -x[0])
    return [(i, r) for (_s, i, r) in candidates]


def _pad(r) -> list:
    return (list(r) + [""] * NUM_COLS)[:NUM_COLS]


def _set_cells(ws, row_num: int, cells: dict) -> None:
    """Write several cells of one row in a single API call ({"F": value, ...})."""
    data = [{"range": f"{col}{row_num}", "values": [[val]]} for col, val in cells.items()]
    with_retries(ws.batch_update, data, value_input_option="USER_ENTERED")


def _append_note(old: str, note: str) -> str:
    old = str(old or "").strip()
    return note if not old else (old if note in old else f"{old} · {note}")


def find_same_payment(all_rows, items):
    """Rows another document already recorded for this same payment, or None.
    A provider's payment receipt and its detail bill for one visit are two
    records of one payment: same provider, same service (or payment) date and
    the same total paid. Rows are grouped by the document they link to."""
    paid = round(sum(_num(it.get("paid_amount", "")) or 0 for it in items), 2)
    if paid <= 0:
        return None
    sdates = [d for d in (parse_date(it.get("service_date", "")) for it in items) if d]
    pdates = [d for d in (parse_date(it.get("payment_date", "")) for it in items) if d]
    provs = " ".join(str(it.get("provider") or "") for it in items).lower()
    groups: dict[str, list] = {}
    for i, r in enumerate(all_rows[1:], start=2):
        r = _pad(r)
        if str(r[7]).strip():
            groups.setdefault(str(r[7]), []).append((i, r))
    def close(a, b):
        return bool(a and b) and min(abs((x - y).days) for x in a for y in b) <= 3
    for rows in groups.values():
        if abs(round(sum(_num(r[5]) or 0 for _, r in rows), 2) - paid) > 0.02:
            continue
        g_sd = [d for d in (cell_to_date(r[0]) for _, r in rows) if d]
        g_pd = [d for d in (cell_to_date(r[8]) for _, r in rows if str(r[8]).strip()) if d]
        if not (close(sdates, g_sd) or close(pdates, g_pd)):
            continue
        gprov = " ".join(str(r[2]) for _, r in rows).lower()
        if provs.strip() and gprov.strip() and fuzz.partial_ratio(provs, gprov) < 60:
            continue
        return rows
    return None


def find_receipt_combo(all_rows, item):
    """Unpaid rows (typically EOB lines) from the same provider whose owed amounts
    add up to this receipt line's payment -- e.g. one lab payment covering two
    billed tests. Returns the best combination or None."""
    amt = _num(item.get("paid_amount", "")) or _num(item.get("patient_portion", ""))
    when = parse_date(item.get("payment_date", "")) or parse_date(item.get("service_date", ""))
    if not amt or when is None:
        return None
    prov = str(item.get("provider") or "").lower()
    unpaid = [u for u in gather_unpaid_rows(all_rows)
              if not prov or not u["provider"]
              or fuzz.partial_ratio(prov, str(u["provider"]).lower()) >= 70]
    combos = find_charge_combos({"date": when, "amount": amt}, unpaid, max_k=4)
    return combos[0] if combos else None


def link_receipt(ws, items, file_cell: str, assume_yes: bool = False,
                 file_name: str = "") -> None:
    all_rows = with_retries(ws.get_all_values)

    # Another document (a detail bill vs. a payment receipt) already recorded
    # this exact payment: note this file on those rows instead of adding more.
    same = find_same_payment(all_rows, items)
    if same:
        row_num, row = same[0]
        note = f"Same payment also in {file_name or 'another document'}"
        _set_cells(ws, row_num, {NOTES_COL: _append_note(row[9], note)})
        CONSOLE.print(f"  [green]-> same payment already on row(s) "
                      f"{', '.join(str(i) for i, _ in same)}; noted this document on row {row_num}.[/green]")
        return

    for it in items:
        pay_date = it.get("payment_date", "")
        matches = find_eob_match(all_rows, it)
        CONSOLE.print(
            f"\n[bold]Receipt line:[/bold] {it.get('service_date','') or '(no service date)'} | "
            f"{it.get('provider','')} | ${it.get('paid_amount','')} "
            f"(owed ${it.get('patient_portion','')})"
        )
        combo = None if matches else find_receipt_combo(all_rows, it)
        if matches:
            CONSOLE.print("  Candidate EOB rows:")
            for n, (row_num, row) in enumerate(matches, 1):
                CONSOLE.print(f"    [{n}] row {row_num}: {row[0]} | {row[2]} | {row[3]} | ${row[4]}")
        elif combo:
            CONSOLE.print("  Pays these unpaid rows together:")
            for c in combo:
                CONSOLE.print(f"    row {c['row']}: {c['date']:%m/%d/%y} | {c['provider']} | "
                              f"{c['svc']} | ${c['owe']:.2f}")
        else:
            CONSOLE.print("  [yellow]No matching EOB rows in sheet.[/yellow]")
        default = "u" if (matches or combo) else "c"
        if assume_yes:
            choice = default
            CONSOLE.print(f"  [dim]auto: {'update matching row(s)' if choice == 'u' else 'create new row'}[/dim]")
        else:
            choice = Prompt.ask("[u]pdate / [c]reate new row / [s]kip",
                                choices=["u", "c", "s"], default=default)
        if choice == "s":
            continue
        if choice == "u" and matches:
            pick = 1
            if len(matches) > 1 and not assume_yes:
                pick = int(Prompt.ask("Which candidate? (number)",
                                       choices=[str(i) for i in range(1, len(matches) + 1)],
                                       default="1"))
            row_num, row = matches[pick - 1]
            cells = {"F": it.get("paid_amount", ""), RECEIPT_COL: file_cell, PAYDATE_COL: pay_date}
            if it.get("fx_note"):
                cells[NOTES_COL] = _append_note(_pad(row)[9], it["fx_note"])
            _set_cells(ws, row_num, cells)
            CONSOLE.print(f"  [green]-> updated row {row_num}.[/green]")
        elif choice == "u" and combo:
            for c in combo:
                cells = {"F": f"{c['owe']:.2f}", RECEIPT_COL: file_cell, PAYDATE_COL: pay_date}
                if it.get("fx_note"):
                    cells[NOTES_COL] = it["fx_note"]
                _set_cells(ws, c["row"], cells)
            CONSOLE.print(f"  [green]-> updated rows {', '.join(str(c['row']) for c in combo)}.[/green]")
        else:
            row = [
                # No service date (e.g. a payment confirmation): date it by the
                # payment, so the row is never written with a blank Date.
                it.get("service_date", "") or pay_date,
                it.get("patient", ""),
                it.get("provider", ""),
                it.get("service_description", ""),
                it.get("patient_portion", ""),
                it.get("paid_amount", ""),
                "",         # EOB File
                file_cell,  # Receipt Filename
                pay_date,   # Payment Date
                it.get("fx_note", ""),  # Notes
            ]
            start_row = with_retries(next_empty_row, ws)
            with_retries(ensure_rows, ws, start_row)
            with_retries(ws.update, values=[row], range_name=f"A{start_row}:{NOTES_COL}{start_row}",
                         value_input_option="USER_ENTERED")
            CONSOLE.print("  [green]-> appended new row.[/green]")
        all_rows = with_retries(ws.get_all_values)


# ---------- run report ----------
class RunReport:
    """What happened to each file in a run, plus things to check afterwards.
    Printed by summarize_run() at the end of `process`."""

    def __init__(self):
        self.file = None
        self.status: dict[str, tuple[str, str]] = {}   # name -> (status, detail)
        self.warnings: list[tuple[str, str]] = []      # (name, message)
        self.leftovers: list[str] = []                 # non-PDF files in the folders

    def start(self, path: Path):
        self.file = path.name

    def set(self, status: str, detail: str = ""):
        """status: written | would-write | duplicate | skipped | failed"""
        if self.file:
            self.status[self.file] = (status, detail)

    def warn(self, msg: str):
        if self.file and (self.file, msg) not in self.warnings:
            self.warnings.append((self.file, msg))


REPORT = RunReport()

# Files people drop in an inbox that aren't documents. Ignored silently.
_JUNK_FILES = {".ds_store", "desktop.ini", "thumbs.db", "icon\r"}
_IMAGE_EXT = {".png", ".jpg", ".jpeg", ".heic", ".heif", ".gif", ".webp", ".tif", ".tiff"}


def find_leftovers(targets) -> list[str]:
    """Non-PDF files in the folders being processed: the tracker never reads them."""
    out = []
    for t in targets:
        if not t.is_dir():
            continue
        for f in sorted(t.iterdir()):
            if (f.is_file() and f.suffix.lower() != ".pdf"
                    and f.name.lower() not in _JUNK_FILES and not f.name.startswith((".", "~$"))):
                out.append(f.name)
    return out


def sheet_todo(vals) -> dict:
    """What the sheet itself says is still missing."""
    unpaid = gather_unpaid_rows(vals)
    by_year: dict[int, list] = {}
    for u in unpaid:
        by_year.setdefault(u["date"].year, []).append(u)
    by_provider: dict[str, list] = {}
    for u in unpaid:
        by_provider.setdefault(str(u["provider"]).strip() or "(no provider)", []).append(u)
    no_date = no_patient = 0
    for r in vals[1:]:
        r = (list(r) + [""] * NUM_COLS)[:NUM_COLS]
        desc = str(r[3])
        if not any(str(c).strip() for c in r) or "Totals" in desc \
                or desc.startswith("Year") or desc == "All years":
            continue
        no_date += not str(r[0]).strip()
        no_patient += not str(r[1]).strip()
    return {"unpaid": unpaid, "by_year": by_year, "by_provider": by_provider,
            "no_date": no_date, "no_patient": no_patient}


def print_sheet_todo(vals) -> None:
    t = sheet_todo(vals)
    CONSOLE.print("\n[bold]Still to do (from the sheet)[/bold]")
    if not t["unpaid"] and not t["no_date"] and not t["no_patient"]:
        CONSOLE.print("  [green]Nothing: every amount owed has a payment recorded.[/green]")
        return
    if t["unpaid"]:
        total = sum(u["owe"] for u in t["unpaid"])
        CONSOLE.print(f"  • [yellow]{len(t['unpaid'])} row(s) owed but not paid yet, "
                      f"${total:,.2f} in all[/yellow] — no receipt or payment recorded:")
        for y in sorted(t["by_year"]):
            us = t["by_year"][y]
            CONSOLE.print(f"      {y}: {len(us)} row(s), ${sum(u['owe'] for u in us):,.2f}")
        top = sorted(t["by_provider"].items(), key=lambda kv: -sum(u["owe"] for u in kv[1]))[:5]
        CONSOLE.print("    Biggest by provider: " + "; ".join(
            f"{name} ({len(us)}, ${sum(u['owe'] for u in us):,.2f})" for name, us in top))
        CONSOLE.print("    [dim]Fix: put the receipts in the inbox and run again, or download the "
                      "card statements that paid them and run `reconcile`. If a bill was "
                      "never paid, it's still due.[/dim]")
    if t["no_date"]:
        CONSOLE.print(f"  • [yellow]{t['no_date']} row(s) have no Date[/yellow] — fill them in, "
                      "or they won't count in the per-year totals.")
    if t["no_patient"]:
        CONSOLE.print(f"  • {t['no_patient']} row(s) have no Patient — fine for a one-person "
                      "sheet; fill them in if the sheet is shared.")


def summarize_run(ws, dry_run: bool) -> None:
    st = REPORT.status
    groups: dict[str, list] = {}
    for name, (status, detail) in st.items():
        groups.setdefault(status, []).append((name, detail))
    CONSOLE.rule("[bold]Run summary")
    labels = [("written", "green", "Filed and written to the sheet"),
              ("would-write", "blue", "Ready to file (dry run: nothing written)"),
              ("duplicate", "dim", "Skipped as copies of a document already filed"),
              ("skipped", "yellow", "Skipped on purpose"),
              ("failed", "red", "Not filed: needs you")]
    for key, color, label in labels:
        items = groups.get(key, [])
        if not items:
            continue
        CONSOLE.print(f"[{color}]{label}: {len(items)}[/{color}]")
        if key in ("written", "would-write"):
            continue
        for name, detail in items:
            CONSOLE.print(f"  [{color}]•[/{color}] {name}" + (f" — {detail}" if detail else ""))

    dups = groups.get("duplicate", [])
    if dups and not dry_run:
        CONSOLE.print("  [dim]Copies stay in the inbox and are skipped on every run; delete "
                      "them once you're happy the original was filed.[/dim]")
    if groups.get("failed"):
        CONSOLE.print("  [dim]Failed files stay where they are: fix them (or run one with "
                      "--type eob/receipt/amazon) and run again.[/dim]")

    if REPORT.warnings:
        CONSOLE.print("\n[bold]Check these[/bold]")
        for name, msg in REPORT.warnings:
            CONSOLE.print(f"  [yellow]•[/yellow] {name} — {msg}")
    if REPORT.leftovers:
        CONSOLE.print("\n[bold]Not read (not PDFs)[/bold]")
        for name in REPORT.leftovers:
            hint = ("an image: print or save it as PDF if it's a document to file"
                    if Path(name).suffix.lower() in _IMAGE_EXT else "only PDFs are read")
            CONSOLE.print(f"  • {name} — {hint}")

    if ws is not None:
        print_sheet_todo(with_retries(ws.get_all_values))
    else:
        CONSOLE.print("\n[dim]Dry run: the sheet wasn't opened, so there's no to-do list "
                      "from it. `hsa.py todo` prints it on its own.[/dim]")
    print_sheet_link(ws)


def print_sheet_link(ws=None) -> None:
    """Print a link to the sheet: the HSA tab itself when it's open, else the
    spreadsheet from SPREADSHEET_ID. Prints nothing if neither is known."""
    if ws is not None:
        url = ws.url
    elif sid := cfg("SPREADSHEET_ID", required=False):
        url = f"https://docs.google.com/spreadsheets/d/{sid}/edit"
    else:
        return
    CONSOLE.print(f"\n[bold]Sheet:[/bold] {url}", soft_wrap=True)


# ---------- pipeline ----------
_PREPARED: dict = {}


def prepare_pdf(pdf_path: Path, client, args):
    """(text, pdf, doc_type, note) for a file: its text layer, the PDF itself when
    the text layer is missing or garbled (else None), and its classification.
    Cached, so classifying everything up front to order the run costs nothing extra."""
    if pdf_path not in _PREPARED:
        text = read_pdf_text(pdf_path)
        # No text layer (a scan or photo): let Claude read the PDF pages directly.
        # Unreadable text layer (a bad automatic OCR of a photo): same thing.
        pdf, note = None, None
        if not text.strip():
            pdf, note = pdf_path, "No text layer (scanned/photo PDF) — sending the PDF itself to Claude."
        elif (g := garbled_ratio(text)) > GARBLED_THRESHOLD:
            pdf, note = pdf_path, (f"Text layer looks garbled ({g:.0%} of words) — "
                                   "sending the PDF itself to Claude.")
        doc_type = args.type or classify(client, text, pdf)
        _PREPARED[pdf_path] = (text, pdf, doc_type, note)
    return _PREPARED[pdf_path]


def process_pdf(pdf_path: Path, client, ws, creds, hsa_root: Path, processed: dict, args) -> None:
    CONSOLE.rule(f"[bold cyan]{pdf_path.name}")
    REPORT.start(pdf_path)

    h = file_hash(pdf_path)
    if h in processed and processed[h].get("duplicate_of") and not args.force:
        CONSOLE.print(f"[dim]Known duplicate of '{processed[h]['duplicate_of']}' — skipping.[/dim]")
        REPORT.set("duplicate", f"copy of {processed[h]['duplicate_of']}")
        return
    if h in processed and not args.force:
        CONSOLE.print(f"[yellow]Already processed as '{processed[h].get('filename', '?')}'.[/yellow]")
        if not Confirm.ask("Process anyway?", default=False):
            REPORT.set("skipped", f"already filed as {processed[h].get('filename', '?')}")
            return

    text, pdf, doc_type, note = prepare_pdf(pdf_path, client, args)
    if note:
        CONSOLE.print(f"[dim]{note}[/dim]")
        REPORT.warn("read from the page images (scan or unreadable text): check the "
                    "item names and amounts on its rows")
    CONSOLE.print(f"Detected type: [bold]{doc_type}[/bold]")
    if doc_type not in ("eob", "receipt", "amazon"):
        CONSOLE.print("[red]Cannot classify. Re-run with --type eob, receipt, or amazon.[/red]")
        REPORT.set("failed", "couldn't tell what kind of document it is; run it alone "
                             "with --type eob, receipt or amazon")
        return

    force_review = False
    order = None
    if doc_type == "amazon":
        pdf_before = pdf
        order = extract_amazon_order(client, text, pdf_path.name, pdf)
        if pdf is None and (order is None or not order.get("all_items")):
            CONSOLE.print("[dim]Nothing read from the text layer — retrying with the PDF itself.[/dim]")
            pdf = pdf_path
            REPORT.warn("read from the page images: check the item names and amounts on its rows")
            order = extract_amazon_order(client, text, pdf_path.name, pdf)
        if order is not None and not order.get("all_items"):
            # No item lines at all: a bare card-terminal slip or payment
            # confirmation, not an itemized order. File it as a receipt.
            CONSOLE.print("[dim]No item lines — this is a payment slip; handling it as a receipt.[/dim]")
            doc_type, pdf, order = "receipt", pdf_before, None
    if doc_type == "eob":
        data = extract_eob(client, text, pdf)
        items = data.get("items", [])
        if not items and pdf is None:
            CONSOLE.print("[dim]Nothing extracted from the text layer — retrying with the PDF itself.[/dim]")
            pdf = pdf_path
            REPORT.warn("read from the page images: check the amounts on its rows")
            data = extract_eob(client, text, pdf)
            items = data.get("items", [])
        # Defense in depth: drop zero / empty patient-responsibility rows even if Claude included them.
        before = len(items)
        items = [it for it in items if (_num(it.get("patient_responsibility", "")) or 0) > 0.005]
        if len(items) < before:
            CONSOLE.print(f"[dim]Filtered out {before - len(items)} zero-share lines.[/dim]")
        if not items:
            CONSOLE.print("[yellow]No EOB line items with non-zero patient responsibility.[/yellow]")
            REPORT.set("skipped", "EOB with nothing for you to pay")
            return
        # Guardrail: extracted patient responsibility must not exceed the EOB's own
        # authoritative "Your share" total. Over-extraction usually means a plan-paid
        # (100%) line was wrongly counted (the chiro/lactation bug). Flag and force review.
        doc_share = eob_document_your_share(text)
        extracted = round(sum(_num(it.get("patient_responsibility", "")) or 0 for it in items), 2)
        if doc_share is None:
            CONSOLE.print("[dim]No document-level 'Your share' total found to cross-check "
                          "(expected for non-Aetna EOBs) — review the amounts below.[/dim]")
        elif extracted > doc_share + 0.02:
            force_review = True
            CONSOLE.print(
                f"[bold red]⚠ Over-extraction check:[/bold red] extracted "
                f"[bold]${extracted:,.2f}[/bold] but this EOB's actual Your-share total is "
                f"[bold]${doc_share:,.2f}[/bold]. A plan-paid (100%) line may be wrongly "
                f"included — verify each line below before filing."
            )
            REPORT.warn(f"EOB amounts (${extracted:,.2f}) are more than its own "
                        f"'Your share' total (${doc_share:,.2f}): check its rows")
        target = canonical_path(items, "eob", data.get("short_description", "misc"),
                                hsa_root, "date", src_filename=pdf_path.name,
                                assume_yes=args.yes and not force_review)
        if target is None:
            REPORT.set("failed", "no usable date found; rename it starting YYYYMMDD and run again")
            return
        target = unique_path(target)
        show_eob_preview(items, pdf_path, target)
    elif doc_type == "receipt":
        data = extract_receipt(client, text, pdf)
        items = data.get("items", [])
        if not items and pdf is None:
            # Text layer present but unreadable (e.g. a bad automatic OCR of a
            # photographed till receipt): retry with the page images.
            CONSOLE.print("[dim]Nothing extracted from the text layer — retrying with the PDF itself.[/dim]")
            pdf = pdf_path
            REPORT.warn("read from the page images: check the item names and amounts on its rows")
            data = extract_receipt(client, text, pdf)
            items = data.get("items", [])
        if not items:
            CONSOLE.print("[yellow]No receipt line items extracted.[/yellow]")
            REPORT.set("failed", "nothing could be read from it; check it's the right file, "
                                 "or run it alone with --type")
            return
        # Only payments belong on a receipt row: a bill showing an amount still
        # due (nothing paid) would otherwise mark its EOB row as settled.
        paid_items = [it for it in items if (_num(it.get("paid_amount", "")) or 0) > 0.005]
        if not paid_items:
            CONSOLE.print("[yellow]This document records no payment (a bill with an amount "
                          "still due?) — nothing to write.[/yellow]")
            REPORT.set("skipped", "a bill with nothing paid yet; add the receipt once it's paid")
            return
        items = paid_items
        currency = detect_currency(data.get("currency"), text)
        if currency != "USD":
            convert_receipt_items(items, currency)
            REPORT.warn(f"paid in {currency}, converted to USD at the ECB rate; the card "
                        "statement may differ slightly")
        target = canonical_path(items, "receipt", data.get("short_description", "misc"),
                                hsa_root, "service_date", src_filename=pdf_path.name,
                                assume_yes=args.yes)
        if target is None:
            REPORT.set("failed", "no usable date found; rename it starting YYYYMMDD and run again")
            return
        target = unique_path(target)
        show_receipt_preview(items, pdf_path, target)
    else:  # amazon (any shop order), read before the branch above
        if order is None:
            CONSOLE.print("[yellow]Could not read the order date from this order invoice "
                          "(no order/ship/charge date in the text, no date at the start of the file name).[/yellow]")
            REPORT.set("failed", "no order date found; rename it starting YYYYMMDD and run again")
            return
        if not order["items"]:
            CONSOLE.print("[yellow]No HSA/FSA-eligible items in this Amazon order — skipping.[/yellow]")
            REPORT.set("skipped", "no HSA/FSA-eligible items in the order")
            return
        if order.get("currency", "USD") != "USD":
            REPORT.warn(f"paid in {order['currency']}, converted to USD at the ECB rate; "
                        "the card statement may differ slightly")
        convert_order(order)
        target = canonical_path([{"date": order["date"]}], "amazon",
                                order["short_description"], hsa_root, "date",
                                src_filename=pdf_path.name, assume_yes=args.yes)
        if target is None:
            REPORT.set("failed", "no usable date found; rename it starting YYYYMMDD and run again")
            return
        target = unique_path(target)
        show_amazon_preview(order, pdf_path, target)

    number = order.get("document_number") if doc_type == "amazon" else data.get("document_number")
    if not _norm_num(number):
        number = claude_json(client, DOCNUM_PROMPT, text, pdf).get("document_number")
    if doc_type == "amazon":
        key = document_key("amazon", number, order["date"], order["amount"])
    else:
        dkey = "date" if doc_type == "eob" else "service_date"
        amt_key = "patient_responsibility" if doc_type == "eob" else "paid_amount"
        dates = sorted(d for d in (parse_date(it.get(dkey, "")) for it in items) if d)
        total = sum(_num(it.get(amt_key, "")) or 0 for it in items)
        key = document_key(doc_type, number,
                           dates[0].strftime("%Y-%m-%d") if dates else "", total)
    # A copy seen earlier in this run is always skipped; --force only lets a file
    # through that matches one processed in a past run.
    dup = find_duplicate(key, processed, self_hash=h, past_runs=not args.force)
    if dup:
        CONSOLE.print(f"[yellow]Duplicate of '{dup}' (same document: {key}) — skipping. "
                      "Pass --force to process it anyway.[/yellow]")
        if not args.dry_run:
            processed[h] = {"filename": pdf_path.name, "duplicate_of": dup, "doc_key": key,
                            "when": datetime.now().isoformat()}
            save_processed(processed)
        REPORT.set("duplicate", f"copy of {dup}")
        return
    _SEEN_THIS_RUN[key] = pdf_path.name

    if args.dry_run:
        CONSOLE.print("[blue]--dry-run: skipping sheet write and file move.[/blue]")
        REPORT.set("would-write")
        return

    # force_review overrides --yes: a flagged over-extraction always needs a human.
    if (force_review or not args.yes) and not Confirm.ask("Proceed?", default=not force_review):
        REPORT.set("skipped", "you chose not to file it")
        return

    # Move first so the Drive lookup can find it by its NEW name.
    if not args.no_move:
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(pdf_path), str(target))
        CONSOLE.print(f"[green]Moved -> {target}[/green]")
        final_path = target
        proc_key = file_hash(target)
        proc_val = {
            "filename": target.name, "original": pdf_path.name,
            "when": datetime.now().isoformat(), "doc_key": key,
        }
    else:
        final_path = pdf_path
        proc_key = h
        proc_val = {"filename": pdf_path.name, "when": datetime.now().isoformat(), "doc_key": key}

    # Wait briefly for Drive desktop client to sync the new name, then look up file ID.
    file_cell = file_cell_value(creds, final_path) if creds else final_path.name

    # Write to the sheet BEFORE recording the file as processed, so a transient
    # API failure here doesn't leave a moved-but-unrecorded file stamped "done".
    if doc_type == "eob":
        append_eob_rows(ws, items, file_cell)
    elif doc_type == "amazon":
        append_amazon_rows(ws, order, file_cell)
    else:
        link_receipt(ws, items, file_cell, assume_yes=args.yes, file_name=final_path.name)

    processed[proc_key] = proc_val
    save_processed(processed)
    REPORT.set("written")


# ---------- reconcile card statements against unpaid EOB rows ----------
# Monthly card statements are the proof-of-payment for many EOB rows, but
# they're full personal-spending statements the classifier can't file. This
# matches medical charges on them to EOB rows whose Patient Responsibility (a
# single line, or a small sum of lines) equals the charge -- because a provider
# usually bills one lump sum per claim, not per service line.
#
# The parser expects Chase-style statement PDFs: a YYYYMMDD statement date in the
# filename, and transaction lines shaped "MM/DD  MERCHANT ...  1,234.56". Many
# card issuers' PDFs look like this; others may need TXN_RE adjusted.
DEFAULT_STATEMENT_GLOB = "*-statements-*.pdf"  # Chase's download filename
# Transaction line: "MM/DD  MERCHANT ...  1,234.56"
TXN_RE = re.compile(r"^(\d{2})/(\d{2})\s+(.*?)\s+(-?[\d,]+\.\d{2})$")
# Merchants worth trying to match. Generous on purpose; a charge still only
# matches when its amount equals an EOB line (or exact sum of a few). Add local
# provider names with STATEMENT_MERCHANTS_EXTRA in .env.
MED_MERCHANT_BASE = (
    r"HEALTH|MEDIC|CLINIC|DENTAL|\bDDS\b|QUEST|LABCORP|SUTTER|HOSPIT|PHARM|LACTATION|"
    r"CHIRO|THERAP|ORTHO|DERM|RADIOL|IMAGING|KAISER|GENETIC|"
    r"ANESTH|PATHOL|OPTOM|VISION|WELLNESS|PEDIATR|OBGYN|ACUPUNC"
)
# Obvious false positives the medical words above would otherwise catch. Add
# your own with STATEMENT_EXCLUDE_EXTRA in .env.
STMT_EXCLUDE_BASE = r"VETERIN"


def statement_glob() -> str:
    return cfg("STATEMENT_GLOB", required=False) or DEFAULT_STATEMENT_GLOB


def _pattern_with_extra(base: str, env_key: str) -> re.Pattern:
    """base regex alternation, plus an optional '|'-separated regex from .env."""
    extra = cfg(env_key, required=False)
    return re.compile(base + ("|" + extra if extra else ""), re.I)


def med_merchant_re() -> re.Pattern:
    return _pattern_with_extra(MED_MERCHANT_BASE, "STATEMENT_MERCHANTS_EXTRA")


def stmt_exclude_re() -> re.Pattern:
    return _pattern_with_extra(STMT_EXCLUDE_BASE, "STATEMENT_EXCLUDE_EXTRA")


def cell_to_date(v):
    """Sheet dates come back as display strings ('1/14/25') or, occasionally,
    as serial numbers (45322). Handle both."""
    d = parse_date(str(v))
    if d:
        return d
    try:
        return datetime(1899, 12, 30) + timedelta(days=int(float(v)))
    except (ValueError, TypeError):
        return None


def parse_statement_charges(path: Path) -> list[dict]:
    """Extract positive charges from one card statement PDF. The filename
    (YYYYMMDD) gives the statement date, used to assign a year to each MM/DD
    transaction (a December line on a January statement belongs to the prior year)."""
    m = re.search(r"(\d{4})(\d{2})(\d{2})", path.name)
    if not m:
        return []
    stmt_year, stmt_month = int(m[1]), int(m[2])
    charges = []
    for ln in read_pdf_text(path).splitlines():
        mt = TXN_RE.match(ln.strip())
        if not mt:
            continue
        mm, dd = int(mt[1]), int(mt[2])
        amt = _num(mt[4])
        if amt is None or amt <= 0:  # skip payments / credits (negative)
            continue
        year = stmt_year - 1 if mm > stmt_month else stmt_year
        try:
            when = datetime(year, mm, dd)
        except ValueError:
            continue
        charges.append({"date": when, "merchant": mt[3].strip(),
                        "amount": round(amt, 2), "file": path.name})
    return charges


def gather_unpaid_rows(vals) -> list[dict]:
    """Data rows that have a Patient Responsibility but no payment recorded yet
    (Paid Amount, Receipt Filename, and Payment Date all blank)."""
    out = []
    for i, r in enumerate(vals[1:], start=2):
        r = (r + [""] * NUM_COLS)[:NUM_COLS]
        desc = str(r[3])
        if "Totals" in desc or desc.startswith("Year") or desc == "All years":
            continue
        owe = _num(r[4])
        if owe is None or owe <= 0:
            continue
        # already has Paid Amount / Receipt Filename / Payment Date
        if str(r[5]).strip() or str(r[7]).strip() or str(r[8]).strip():
            continue
        sd = cell_to_date(r[0])
        if sd is None:
            continue
        out.append({"row": i, "date": sd, "patient": r[1], "provider": r[2],
                    "svc": desc, "owe": owe})
    return out


def find_charge_combos(charge, unpaid, window_days=450, spread_days=60, max_k=3):
    """Row-sets whose owed amounts sum to the charge, whose service dates fall on
    or before the charge date (within window_days) and cluster within spread_days.
    Returns smallest combos first, ranked by service date closest to the charge."""
    cd, amt = charge["date"], charge["amount"]
    pool = [u for u in unpaid
            if u["date"] <= cd + timedelta(days=2)
            and (cd - u["date"]).days <= window_days]
    res = []
    for k in range(1, max_k + 1):
        for combo in itertools.combinations(pool, k):
            if abs(sum(c["owe"] for c in combo) - amt) < 0.011:
                ds = [c["date"] for c in combo]
                if (max(ds) - min(ds)).days <= spread_days:
                    res.append(combo)
        if res:
            break  # prefer the fewest rows that explain the charge
    res.sort(key=lambda cb: (cd - max(c["date"] for c in cb)).days)
    return res


def _fmt_combo(combo) -> str:
    return "  +  ".join(
        f"row {c['row']}: {c['date'].strftime('%-m/%d/%y')} {c['svc'][:28]} ${c['owe']:g}"
        for c in combo
    )


CANONICAL_NAME_RE = re.compile(r"^\d{4}-\d{2}-\d{2}_(eob|receipt|amazon)_[a-z0-9-]+(?:_\d+)?\.pdf$",
                                re.IGNORECASE)


def is_canonical_name(p: Path) -> bool:
    return bool(CANONICAL_NAME_RE.match(p.name))


# ---------- duplicate copies of the same document ----------
# Two files can be the same document (a scan and an annotated copy, a download
# saved twice). Their bytes differ, so the file hash in processed.json can't
# tell. Instead each document gets a content key -- its own invoice/receipt/
# order number when it has one, else date + total -- and a second file with a
# key already seen (this run or a past one) is skipped.
_SEEN_THIS_RUN: dict[str, str] = {}

# Asked on its own only when the main extraction returned no number: a single
# focused question is much more reliable on annotated or messy scans.
DOCNUM_PROMPT = """What is the invoice / receipt / order / transaction number printed on this \
document (in any language, e.g. "Factuurnummer", "Invoice #", "Receipt No.")? Ignore handwritten \
notes and ignore account, member, patient, customer and phone numbers.
Respond with ONLY JSON: {"document_number": "<the number>"} or {"document_number": null}."""


def _norm_num(n) -> str:
    return re.sub(r"[^a-z0-9]", "", str(n or "").lower())


def document_key(doc_type: str, number, date: str, total: float) -> str:
    num = _norm_num(number)
    if len(num) >= 5:  # short numbers ("1", "A12") are too easy to collide
        return f"{doc_type}:no:{num}"
    d = parse_date(date)
    return f"{doc_type}:{d.strftime('%Y-%m-%d') if d else date}:{total:.2f}"


def find_duplicate(key: str, processed: dict, self_hash: str = "",
                   past_runs: bool = True) -> str | None:
    """File name of an earlier copy of this document, or None. The file's own
    earlier record (same hash, e.g. when rebuilding a sheet) is not a copy."""
    if key in _SEEN_THIS_RUN:
        return _SEEN_THIS_RUN[key]
    if not past_runs:
        return None
    for h, v in processed.items():
        if h != self_hash and v.get("doc_key") == key and not v.get("duplicate_of"):
            return v.get("filename") or v.get("original") or "an earlier file"
    return None


def _inbox_sort_key(p: Path):
    """Sort by name, but put a copy right after its original: '<name> - with
    notes.pdf', '<name> (1).pdf' and '<name> copy.pdf' follow '<name>.pdf', so
    the plain original is the one that gets processed and the copy skipped."""
    base = re.sub(r"(\s+-\s+.*|\s*\(\d+\)|\s+copy)$", "", p.stem, flags=re.IGNORECASE)
    return (base.lower(), len(p.name), p.name)


def gather_pdfs(target: Path, include_filed: bool = False):
    """Return PDFs to process. When walking a folder, skip files that are already
    canonically named (YYYY-MM-DD_type_slug.pdf) -- they were almost certainly
    produced by a prior run, and re-processing them duplicates sheet rows and
    creates _2/_3 file copies."""
    if target.is_file() and target.suffix.lower() == ".pdf":
        return [target]
    if target.is_dir():
        all_pdfs = sorted((p for p in target.iterdir() if p.suffix.lower() == ".pdf"),
                          key=_inbox_sort_key)
        new_pdfs = all_pdfs if include_filed else [p for p in all_pdfs if not is_canonical_name(p)]
        skipped = len(all_pdfs) - len(new_pdfs)
        if skipped:
            CONSOLE.print(
                f"[dim]Skipped {skipped} already-canonical PDF(s) in {target.name}/. "
                f"Pass them explicitly to re-process.[/dim]"
            )
        return new_pdfs
    return []


# ---------- subcommands ----------
def cmd_process(args) -> None:
    # Moves are auto-confirmed by default; pass --confirm to be prompted per file.
    # (An explicit --yes also forces no prompts, even alongside --confirm.)
    args.yes = args.yes or not args.confirm
    if args.patient:
        os.environ["HSA_PATIENT_NAME"] = args.patient  # read by default_patient()
    targets = [Path(p) for p in args.path] if args.path else [Path(cfg("INBOX_PATH"))]
    hsa_root = Path(cfg("HSA_ROOT"))
    pdfs = [p for t in targets for p in gather_pdfs(t, include_filed=args.include_filed)]
    REPORT.leftovers = find_leftovers(targets)
    if not pdfs:
        CONSOLE.print(f"[yellow]No PDFs found at {', '.join(map(str, targets))}[/yellow]")
        for name in REPORT.leftovers:
            CONSOLE.print(f"  [dim]Not read (not a PDF): {name}[/dim]")
        return
    CONSOLE.print(f"Found {len(pdfs)} PDF(s) to process.\n")

    client = claude_client()
    if args.dry_run:
        ws = None
        creds = None
    else:
        creds = google_creds()
        ws = open_sheet(gspread.authorize(creds))
        ensure_headers(ws)
        clear_totals(ws)  # remove old summary so appends stay contiguous
    processed = load_processed()

    # EOBs first: a receipt can only be linked to an EOB row that already exists.
    if len(pdfs) > 1 and not args.type:
        CONSOLE.print("[dim]Classifying files first, so EOBs are filed before the receipts "
                      "that pay them...[/dim]")
        rank = {"eob": 0, "receipt": 1, "amazon": 2}
        def order(p):
            if file_hash(p) in processed and not args.force:
                return 3  # will be skipped or asked about; don't spend a call on it
            try:
                return rank.get(prepare_pdf(p, client, args)[2], 3)
            except Exception:
                return 3  # process_pdf reports the error in its place
        pdfs = sorted(pdfs, key=order)  # stable: name order kept within a type

    for pdf in pdfs:
        try:
            process_pdf(pdf, client, ws, creds, hsa_root, processed, args)
        except Exception as e:
            CONSOLE.print(f"[red]Error processing {pdf.name}: {e}[/red]")
            REPORT.start(pdf)
            REPORT.set("failed", f"error: {e}")

    if ws is not None:
        write_totals(ws)
    summarize_run(ws, args.dry_run)


def cmd_todo(args) -> None:
    """Print what the sheet says is still missing, without processing anything."""
    ws = open_sheet(gspread_client())
    print_sheet_todo(with_retries(ws.get_all_values))
    print_sheet_link(ws)


def cmd_rename(args) -> None:
    folder = Path(args.folder)
    hsa_root = Path(cfg("HSA_ROOT"))
    pdfs = [p for p in folder.rglob("*.pdf") if p.parent.name != "inbox"]
    CONSOLE.print(f"Found {len(pdfs)} PDF(s) to consider renaming.\n")
    if not pdfs:
        return

    client = claude_client()
    ws = None if args.dry_run else open_sheet(gspread_client())
    if ws:
        ensure_headers(ws)

    log = []
    for pdf in pdfs:
        try:
            text = read_pdf_text(pdf)
            doc_type = classify(client, text)
            if doc_type == "eob":
                data = extract_eob(client, text); date_key = "date"
            elif doc_type == "receipt":
                data = extract_receipt(client, text); date_key = "service_date"
            else:
                CONSOLE.print(f"[yellow]Skip (unknown type): {pdf.name}[/yellow]")
                continue
            items = data.get("items", [])
            if not items:
                CONSOLE.print(f"[yellow]Skip (no items): {pdf.name}[/yellow]")
                continue
            target = canonical_path(items, doc_type,
                                     data.get("short_description", "misc"),
                                     hsa_root, date_key, src_filename=pdf.name,
                                     assume_yes=args.dry_run)
            if target is None:
                continue
            target = unique_path(target)
            try:
                rel = target.relative_to(hsa_root)
            except ValueError:
                rel = target
            CONSOLE.print(f"  {pdf.name}\n    -> {rel}")
            log.append({"from": str(pdf), "to": str(target), "type": doc_type})

            if not args.dry_run:
                target.parent.mkdir(parents=True, exist_ok=True)
                old_name = pdf.name
                shutil.move(str(pdf), str(target))
                # update any sheet rows whose plain-text filename matches the old name.
                # (Cells containing =HYPERLINK formulas show the URL on read; we'd need
                #  the underlying formula to rewrite them — skip those.)
                all_rows = ws.get_all_values()
                for i, row in enumerate(all_rows[1:], start=2):
                    row = (row + [""] * NUM_COLS)[:NUM_COLS]
                    # col G (idx 6) = EOB File, col H (idx 7) = Receipt Filename
                    if row[6] == old_name:
                        ws.update(values=[[target.name]], range_name=f"G{i}")
                    if row[7] == old_name:
                        ws.update(values=[[target.name]], range_name=f"{RECEIPT_COL}{i}")
        except Exception as e:
            CONSOLE.print(f"[red]Error: {pdf.name}: {e}[/red]")

    (PROJECT_DIR / "rename_log.json").write_text(json.dumps(log, indent=2, default=str))
    CONSOLE.print(f"\nLog written to {PROJECT_DIR / 'rename_log.json'}")


def cmd_migrate(_args) -> None:
    ws = open_sheet(gspread_client())
    migrate_legacy_sheet(ws)


def cmd_links(_args) -> None:
    """Scan the sheet; for any EOB File / Receipt File cell that is plain text
    (not a =HYPERLINK formula), look up the Drive file ID and replace with a
    HYPERLINK formula. Files not found in Drive are left as plain text."""
    creds = google_creds()
    ws = open_sheet(gspread.authorize(creds))
    n = len(ws.get_all_values())
    formula_rows = ws.get(f'A1:{NOTES_COL}{n}', value_render_option='FORMULA')
    updates = []  # collected so we can write in ONE batch (Sheets caps writes/min)
    missing = 0
    already = 0
    for i, row in enumerate(formula_rows, start=1):
        row = (row + [""] * NUM_COLS)[:NUM_COLS]
        for col_idx, col_letter in [(6, "G"), (7, "H")]:
            cell = str(row[col_idx]).strip()
            if not cell:
                continue
            if cell.startswith("=HYPERLINK"):
                already += 1
                continue
            # plain text filename — look it up
            name = cell
            fid = drive_file_id(creds, Path(name), retries=2, delay=1.0)
            if fid:
                updates.append({"range": f"{col_letter}{i}",
                                "values": [[hyperlink_formula(fid, name)]]})
                CONSOLE.print(f"[green]row {i} col {col_letter}[/green]: linked {name}")
            else:
                missing += 1
                CONSOLE.print(f"[yellow]row {i} col {col_letter}[/yellow]: {name} not in Drive")
    # One batched write per 200 cells keeps us under the per-minute write quota
    # that one-call-per-cell used to blow through.
    for chunk_start in range(0, len(updates), 200):
        chunk = updates[chunk_start:chunk_start + 200]
        with_retries(ws.batch_update, chunk, value_input_option="USER_ENTERED")
    CONSOLE.print(f"\nDone. Linked {len(updates)}, already-linked {already}, missing {missing}.")


def cmd_totals(_args) -> None:
    """Recompute the summary block from whatever is currently in the sheet."""
    ws = open_sheet(gspread_client())
    ensure_headers(ws)
    clear_totals(ws)
    write_totals(ws)


def cmd_reconcile(args) -> None:
    """Match medical charges on card statements to unpaid EOB rows and
    fill in Paid Amount, plus Receipt Filename (the statement PDF) and Payment Date."""
    stmt_dir = Path(args.statements) if args.statements else Path(cfg("INBOX_PATH"))
    glob = statement_glob()
    statements = sorted(stmt_dir.glob(glob))
    if not statements:
        CONSOLE.print(f"[yellow]No statement PDFs ({glob}) in {stmt_dir}[/yellow]")
        return
    CONSOLE.print(f"Reading {len(statements)} statement(s)…")

    charges = []
    for s in statements:
        try:
            charges += parse_statement_charges(s)
        except Exception as e:
            CONSOLE.print(f"[yellow]Could not read {s.name}: {e}[/yellow]")
    med, exclude = med_merchant_re(), stmt_exclude_re()
    charges = [c for c in charges
               if med.search(c["merchant"]) and not exclude.search(c["merchant"])]
    charges.sort(key=lambda c: c["date"])
    CONSOLE.print(f"{len(charges)} medical-looking charge(s) to consider.\n")

    ws = open_sheet(gspread_client())
    ensure_headers(ws)
    unpaid = gather_unpaid_rows(with_retries(ws.get_all_values))
    CONSOLE.print(f"{len(unpaid)} unpaid EOB row(s) in the sheet.\n")

    applied = 0
    for charge in charges:
        combos = find_charge_combos(charge, unpaid, window_days=args.window)
        if not combos:
            continue
        CONSOLE.print(
            f"[bold cyan]CHARGE[/bold cyan] {charge['date'].strftime('%-m/%d/%y')}  "
            f"[bold]${charge['amount']:,.2f}[/bold]  {charge['merchant']}  "
            f"[dim]({charge['file']})[/dim]"
        )
        for n, combo in enumerate(combos, 1):
            CONSOLE.print(f"   [{n}] {_fmt_combo(combo)}")

        if args.dry_run:
            CONSOLE.print("[blue]  --dry-run: not writing.[/blue]\n")
            continue

        if args.yes:
            pick = 1
            CONSOLE.print("[dim]  auto: applying [1][/dim]")
        else:
            choice = Prompt.ask(
                "  Apply which row-set? (number) / [s]kip",
                choices=[str(i) for i in range(1, len(combos) + 1)] + ["s"],
                default="1",
            )
            if choice == "s":
                CONSOLE.print()
                continue
            pick = int(choice)

        combo = combos[pick - 1]
        pay_date = charge["date"].strftime("%-m/%d/%y")
        statement = charge["file"]  # e.g. 20240122-statements-1234-.pdf
        for c in combo:
            with_retries(ws.update, values=[[c["owe"]]], range_name=f"F{c['row']}",
                         value_input_option="USER_ENTERED")
            # Receipt Filename = the statement PDF; Payment Date = the charge date.
            # The payment source (card + last 4) is intentionally left out of Notes:
            # the statement filename already encodes the account, so it's redundant.
            with_retries(ws.update, values=[[statement]], range_name=f"{RECEIPT_COL}{c['row']}",
                         value_input_option="USER_ENTERED")
            with_retries(ws.update, values=[[pay_date]], range_name=f"{PAYDATE_COL}{c['row']}",
                         value_input_option="USER_ENTERED")
        applied += 1
        # don't let these rows match a later charge too
        used = {c["row"] for c in combo}
        unpaid = [u for u in unpaid if u["row"] not in used]
        CONSOLE.print(f"[green]  -> filled {len(combo)} row(s).[/green]\n")

    CONSOLE.print(f"[green]Done. Reconciled {applied} charge(s).[/green] "
                  f"[dim](Paid Amount feeds the live 'Spent' totals automatically.)[/dim]")


# ---------- superbill reconciliation ----------
# A superbill is a provider "Statement for Insurance Reimbursement": the patient
# pays the full fee out of pocket, then insurance reimburses (fee - responsibility),
# so the NET cost = the EOB's patient responsibility. We therefore match a superbill
# session to its EOB row by SERVICE DATE + CPT (not amount -- the gross fee won't
# equal the net), and record Paid = the row's existing patient responsibility, with
# a note capturing what was paid and reimbursed.
SUPERBILL_MARKER = re.compile(r"superbill|statement for insurance reimbursement", re.I)
# "MM/DD/YYYY [POS] CPT ... $fee" -- captures date, 5-digit CPT, first $ amount on the line.
SESSION_RE = re.compile(
    r"(\d{2}/\d{2}/\d{4})\s+(?:[A-Za-z0-9\-]+\s+)?(\d{5})\b[^\n$]*?\$([\d,]+(?:\.\d{2})?)"
)


def parse_superbill(path: Path):
    """Return {'sessions': [{date, cpt, gross}]} if the PDF is a superbill, else None."""
    text = read_pdf_text(path)
    if not SUPERBILL_MARKER.search(text):
        return None
    sessions = []
    for m in SESSION_RE.finditer(text):
        d = parse_date(m.group(1))
        gross = _num(m.group(3))
        if d and gross:
            sessions.append({"date": d, "cpt": m.group(2), "gross": round(gross, 2)})
    return {"sessions": sessions} if sessions else None


def _superbill_slug(sessions) -> str:
    return "therapy" if any(s["cpt"].startswith("908") for s in sessions) else "medical"


def dedupe_superbills(paths):
    """Group superbill PDFs by identical session content. Returns list of
    (canonical_path, parsed, [duplicate_paths]); the shortest filename wins."""
    groups, order = {}, []
    for p in paths:
        parsed = parse_superbill(p)
        if not parsed:
            continue
        key = tuple(sorted((s["date"].date().isoformat(), s["cpt"], s["gross"])
                           for s in parsed["sessions"]))
        if key not in groups:
            groups[key] = {"path": p, "parsed": parsed, "dups": []}
            order.append(key)
        elif len(p.name) < len(groups[key]["path"].name):
            groups[key]["dups"].append(groups[key]["path"])
            groups[key]["path"], groups[key]["parsed"] = p, parsed
        else:
            groups[key]["dups"].append(p)
    return [(groups[k]["path"], groups[k]["parsed"], groups[k]["dups"]) for k in order]


def _rows_for_session(fvals, session):
    """Sheet rows whose service date + CPT match a superbill session."""
    hits = []
    for i, r in enumerate(fvals[1:], start=2):
        r = (r + [""] * NUM_COLS)[:NUM_COLS]
        if session["cpt"] not in str(r[3]):
            continue
        d = cell_to_date(r[0])
        if not d or d.date() != session["date"].date():
            continue
        hits.append({
            "row": i, "net": _num(r[4]),
            "paid": bool(str(r[5]).strip() or str(r[7]).strip() or str(r[8]).strip()),
            "note": str(r[9]).strip(),  # existing free-text Notes, if any
        })
    return hits


def cmd_superbill(args) -> None:
    """Reconcile provider superbills against EOB rows: match by date+CPT, record
    Paid = net responsibility, file the superbill, and consolidate duplicate rows."""
    src = Path(args.path) if args.path else Path(cfg("INBOX_PATH"))
    candidates = [src] if src.is_file() else sorted(src.glob("*.pdf"))
    bills = dedupe_superbills(candidates)
    if not bills:
        CONSOLE.print(f"[yellow]No superbills found in {src}[/yellow]")
        return
    dup_count = sum(len(d) for _, _, d in bills)
    CONSOLE.print(f"Found {len(bills)} unique superbill(s)"
                  + (f" ([dim]{dup_count} duplicate file(s) ignored[/dim])" if dup_count else "") + ".\n")

    creds = google_creds()
    ws = open_sheet(gspread.authorize(creds))
    ensure_headers(ws)
    hsa_root = Path(cfg("HSA_ROOT"))
    n = len(with_retries(ws.get_all_values))
    fvals = with_retries(ws.get, f"A1:{NOTES_COL}{n}", value_render_option="FORMULA")

    updates, deletes, marked, skipped = [], [], 0, 0
    for path, parsed, dups in bills:
        slug = _superbill_slug(parsed["sessions"])
        earliest = min(s["date"] for s in parsed["sessions"])
        filed_name, url = None, None  # lazily filed on first use

        for s in sorted(parsed["sessions"], key=lambda x: x["date"]):
            active = [m for m in _rows_for_session(fvals, s)
                      if m["row"] not in deletes and m["row"] not in {u[0] for u in updates}]
            ds = s["date"].strftime("%-m/%d/%y")
            if not active:
                CONSOLE.print(f"[yellow]  {ds} {s['cpt']}: no EOB row in sheet — skipped.[/yellow]")
                continue
            unpaid = [m for m in active if not m["paid"]]
            if len(active) == 1 and active[0]["paid"]:
                CONSOLE.print(f"[dim]  {ds} {s['cpt']}: already paid — skipped.[/dim]")
                skipped += 1
                continue

            # keeper = an unpaid row if present, else the first; others get consolidated away
            keeper = (unpaid or active)[0]
            others = [m for m in active if m["row"] != keeper["row"]]
            net = keeper["net"]
            reimb = round(s["gross"] - (net or 0), 2)

            if others and not args.yes and not args.dry_run:
                CONSOLE.print(f"[bold]  {ds} {s['cpt']}[/bold]: {len(active)} rows for one session — "
                              f"keep row {keeper['row']}, delete {[m['row'] for m in others]}?")
                if not Confirm.ask("  consolidate", default=True):
                    skipped += 1
                    continue

            # file the superbill on first actual use (ID looked up before the move stays valid)
            if filed_name is None and not args.dry_run:
                fid = drive_file_id(creds, path, retries=3, delay=2.0)
                target = unique_path(hsa_root / f"{earliest.year} HSA"
                                     / f"{earliest.strftime('%Y-%m-%d')}_superbill_{slug}.pdf")
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(path), str(target))
                filed_name = target.name
                url = f"https://drive.google.com/file/d/{fid}/view" if fid else None

            # Notes gets the human-readable superbill summary; Receipt Filename gets
            # the filed superbill PDF (as a HYPERLINK when we have the Drive URL).
            note_text = f"Superbill: paid ${s['gross']:g}, reimbursed ${reimb:g}"
            folded = [m["note"] for m in ([keeper] + others)
                      if m["note"] and "Superbill" not in m["note"]]
            if folded:
                note_text += "; also " + "; ".join(folded)
            fname = filed_name or path.name
            file_cell = f'=HYPERLINK("{url}", "{fname}")' if url else fname

            CONSOLE.print(f"[green]  {ds} {s['cpt']}[/green]: row {keeper['row']} paid ${net:g}"
                          + (f", consolidating {[m['row'] for m in others]}" if others else ""))
            updates.append((keeper["row"], net, file_cell, note_text))
            deletes.extend(m["row"] for m in others)
            marked += 1

    if args.dry_run:
        CONSOLE.print(f"\n[blue]--dry-run:[/blue] would mark {marked}, consolidate/delete "
                      f"{len(deletes)}, skip {skipped}. Nothing written.")
        return
    if not updates and not deletes:
        CONSOLE.print("[yellow]Nothing to reconcile.[/yellow]")
        return

    for row, net, file_cell, note_text in updates:
        with_retries(ws.update, values=[[net]], range_name=f"F{row}", value_input_option="USER_ENTERED")
        with_retries(ws.update, values=[[file_cell]], range_name=f"{RECEIPT_COL}{row}", value_input_option="USER_ENTERED")
        with_retries(ws.update, values=[[note_text]], range_name=f"{NOTES_COL}{row}", value_input_option="USER_ENTERED")
    for row in sorted(set(deletes), reverse=True):  # bottom-to-top so indices stay valid
        with_retries(ws.delete_rows, row)
    clear_totals(ws)
    write_totals(ws)
    CONSOLE.print(f"\n[green]Done. Marked {marked} session(s) paid, "
                  f"removed {len(set(deletes))} duplicate row(s).[/green]")


def cmd_reset(_args) -> None:
    ws = open_sheet(gspread_client())
    CONSOLE.print(f"This will WIPE the '{ws.title}' tab and write only the header row.")
    if not Confirm.ask("Continue?", default=False):
        return
    ws.clear()
    ws.update(values=[SHEET_HEADERS], range_name=HEADER_RANGE)
    CONSOLE.print("[green]Sheet reset. Headers in row 1.[/green]")


# ---------- entry point ----------
def main() -> None:
    parser = argparse.ArgumentParser(prog="hsa", description="HSA receipt + EOB tracker.")
    sub = parser.add_subparsers(dest="cmd")

    p_proc = sub.add_parser("process", help="Process PDFs (default).")
    p_proc.add_argument("path", nargs="*", help="PDFs or folders. Default: $INBOX_PATH.")
    p_proc.add_argument("--type", choices=["eob", "receipt", "amazon"], help="Override classification.")
    p_proc.add_argument("--confirm", action="store_true",
                        help="Prompt before each move (default: auto-confirm).")
    p_proc.add_argument("--yes", action="store_true",
                        help="Force auto-confirm (default; overrides --confirm).")
    p_proc.add_argument("--dry-run", action="store_true", help="Show extraction only.")
    p_proc.add_argument("--no-move", action="store_true", help="Don't rename/move file.")
    p_proc.add_argument("--force", action="store_true", help="Process even if already processed or a duplicate of another document.")
    p_proc.add_argument("--include-filed", action="store_true",
                        help="Also take already-filed YYYY-MM-DD_type_slug.pdf files from the "
                             "folders given (to rebuild a sheet; use with --no-move --force).")
    p_proc.add_argument("--patient", metavar="NAME",
                        help="Who this run is for: the Patient on rows whose document "
                             "names no one (Amazon orders). Overrides $HSA_PATIENT_NAME.")

    p_ren = sub.add_parser("rename", help="One-shot rename existing PDFs.")
    p_ren.add_argument("--folder", required=True)
    p_ren.add_argument("--dry-run", action="store_true")

    p_rec = sub.add_parser("reconcile",
                           help="Match card-statement charges to unpaid EOB rows and fill in payments.")
    p_rec.add_argument("--statements",
                       help="Folder holding statement PDFs matching $STATEMENT_GLOB "
                            "(default glob *-statements-*.pdf; default folder $INBOX_PATH).")
    p_rec.add_argument("--yes", action="store_true",
                       help="Auto-apply the top candidate for each charge (no prompt).")
    p_rec.add_argument("--dry-run", action="store_true", help="Show matches, write nothing.")
    p_rec.add_argument("--window", type=int, default=450,
                       help="Max days between service date and charge (default 450).")

    p_sb = sub.add_parser("superbill",
                          help="Reconcile provider superbills (paid OOP, insurance reimbursed) to EOB rows.")
    p_sb.add_argument("path", nargs="?", help="Superbill PDF or folder. Default: $INBOX_PATH.")
    p_sb.add_argument("--yes", action="store_true",
                      help="Auto-consolidate duplicate rows without prompting.")
    p_sb.add_argument("--dry-run", action="store_true", help="Show the plan, write nothing.")

    sub.add_parser("migrate", help="Migrate legacy 4-column sheet to new 10-column layout.")
    sub.add_parser("reset", help="WIPE the HSA tab and write a fresh header row.")
    sub.add_parser("links", help="Rebuild HYPERLINK formulas for plain-text filenames in the sheet.")
    sub.add_parser("totals", help="Recompute the totals / per-year summary block at the bottom.")
    sub.add_parser("todo", help="List what the sheet still needs: rows owed but not paid, rows without a date.")

    # Treat bare args as "process <args>".
    argv = sys.argv[1:]
    known = {"process", "rename", "reconcile", "superbill", "migrate", "reset", "links",
             "totals", "todo", "-h", "--help"}
    if not argv or argv[0] not in known:
        argv = ["process", *argv]

    args = parser.parse_args(argv)
    if args.cmd == "rename":
        cmd_rename(args)
    elif args.cmd == "reconcile":
        cmd_reconcile(args)
    elif args.cmd == "superbill":
        cmd_superbill(args)
    elif args.cmd == "migrate":
        cmd_migrate(args)
    elif args.cmd == "reset":
        cmd_reset(args)
    elif args.cmd == "links":
        cmd_links(args)
    elif args.cmd == "totals":
        cmd_totals(args)
    elif args.cmd == "todo":
        cmd_todo(args)
    else:
        cmd_process(args)


if __name__ == "__main__":
    main()
