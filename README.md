# Invoice → GST Working Sheet

Uploads one or more THE EVENTORS invoice PDFs, pulls out the fields your GST Working
sheet needs, and writes them into a copy of that workbook — inserting into the right
month block, recomputing the block's totals, creating a new month block if needed, or
building a brand-new file if you don't upload one.

Tested end-to-end against your actual May 2026 sheet: removing invoice 175's row and
re-running it through this pipeline reproduces the row and the month's totals exactly.

## Run it locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

Opens at `http://localhost:8501`.

## Deploy it for free (so it's a real web app, not just local)

1. Push this folder to a **public or private GitHub repo**.
2. Go to [share.streamlit.io](https://share.streamlit.io), sign in with GitHub.
3. "New app" → pick the repo → set main file to `app.py` → Deploy.
4. You get a permanent `https://yourapp.streamlit.app` URL. Free tier, sleeps after
   inactivity, wakes on the next visit in a few seconds.

No server to manage, no LibreOffice dependency (see note below).

## Test the fixes

Install the development dependency and run the regression suite:

```bash
pip install -r requirements-dev.txt
pytest -q
```

The tests cover date-only values, decimal amounts, intra/inter-state handling,
header repair, printed invoice values, month total formulas, new workbook creation,
and duplicate invoice handling. Add representative local PDFs under
`tests/fixtures/` when available; this repository did not include PDF fixtures.

## How it works

- `extractor.py` — opens the PDF with `pdfplumber`, normalizes text, extracts invoice
  fields, and returns non-fatal warnings for missing or inconsistent values.
- `excel_updater.py` — detects month-block headers using known aliases, repairs obvious
  header typos, preserves existing formatting, inserts new rows, keeps printed invoice
  tax/total values as values, and rewrites only monthly `SUM` formulas.
- `app.py` — the Streamlit UI: upload PDFs and an optional workbook → extract → edit
  and review warning rows → generate and download the updated workbook.

## Known limitations / things to check before you trust it blindly

- **Duplicate invoices are skipped**, matched on invoice number. Re-uploading the
  same PDF twice is a no-op, not a double entry.
- **New rows land at the end of their month block**, not sorted by date. The totals
  are still correct either way; if you want strict date order, that's a small addition
  to `excel_updater.py` (insert-in-position instead of insert-before-total).
- **Extraction is template-specific.** It works because every invoice comes from
  the same generator (so the text layout is consistent). If the invoice template
  ever changes noticeably, the regex patterns in `extractor.py` need a matching
  tweak — check the "extracted field values" expander in the app after processing
  a batch from a new-looking invoice, before trusting the download.
- **No LibreOffice recalculation step.** The workbook uses real monthly `SUM` formulas,
  not hardcoded monthly totals, so Excel or Google Sheets recalculates them when opened.
- **Seller state code (`07`, Delhi) is hardcoded** in `extractor.py` — fine unless
  the business itself moves states.
