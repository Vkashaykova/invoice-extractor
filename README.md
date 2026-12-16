# Invoice Extractor

Extracts structured data from Bulgarian invoices and fiscal receipts (PDF or phone photo) with the Claude API and exports it to Excel, including line-item detail for SAF-T tax reporting.

This is a personal learning project: I'm using it to learn how to build reliable LLM features, from prompting to validating the model's output.

## What it does

1. You upload PDFs or photos of invoices and receipts (PDF, JPG, PNG, WEBP, HEIC).
2. Each document is sent to Claude together with an extraction prompt.
3. The model returns JSON: invoice number, date, supplier, company ID (ЕИК), VAT number, net amount, VAT, total, currency, and every line item.
4. The results are checked in code and written to an Excel file with two sheets:
   - **Summary by document**: one row per invoice.
   - **Line items (SAF-T)**: one row per product or service.
5. Documents that look uncertain are highlighted in yellow for human review.

## How the output is validated

An LLM can return numbers that look right but aren't, so the model's output is not trusted as is:

- **Arithmetic check**: if net + VAT differs from the total by more than 0.05, the document is marked as low confidence.
- **Number parsing**: amounts are normalised from European and US formats (`1.234,56`, `1,234.56`, `1 234,56 лв.`) before any calculation.
- **Confidence flag**: uncertain documents are highlighted for review instead of being silently accepted.
- **Prompt rules**: the prompt tells the model not to invent values it cannot see on the document.

## Cost control

- **Cache keyed by content hash + prompt version**: re-uploading the same file does not call the API again. When the prompt changes, the version changes and old results are no longer reused.
- **Deduplication within a batch**: identical files uploaded together are sent to the API only once.
- **Image preprocessing**: photos are rotated using EXIF data and resized before sending.
- Token usage and estimated cost are reported per run.

## Privacy

Documents contain business and personal data, so:

- the web app keeps its cache only in the current browser session, not shared between users;
- uploaded files are written only to a temporary folder that is deleted after processing;
- no real invoices are stored in this repository.

## Tech stack

Python, Claude API (`anthropic`), Streamlit, Pillow (+ `pillow-heif`), openpyxl, pytest.

## Running locally

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Create `.streamlit/secrets.toml`:

```toml
ANTHROPIC_API_KEY = "your-key"
APP_PASSWORD = "choose-a-password"
```

Start the web app:

```bash
streamlit run app.py
```

Run the tests:

```bash
pytest -v
```

## Known limitations

- Single shared password; there are no user accounts yet.
- The size limit is checked before images are resized, so some large phone photos are rejected unnecessarily.
- Results disappear when the browser page is refreshed.

## Next steps

- Keep results across several batches in one Excel file.
- Structured outputs / tool use instead of parsing free-form JSON.
- An evaluation set of test invoices to measure extraction accuracy when the prompt changes.
- Suggested accounting entries based on a chart of accounts, confirmed by a human.