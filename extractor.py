"""Extract normalized invoice fields from text-based THE EVENTORS PDFs.

The parser is intentionally conservative: a missing value is kept as ``None``
and reported in ``warnings`` instead of being silently converted to zero.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path
from typing import Iterable

import pdfplumber


SELLER_STATE_CODE = "07"  # THE EVENTORS is Delhi-based.
MONTH_NAMES = {
    name.lower(): index
    for index, name in enumerate(
        ("January", "February", "March", "April", "May", "June",
         "July", "August", "September", "October", "November", "December"),
        start=1,
    )
}

# Accept both western grouping (12,345.67) and Indian grouping (1,07,000).
AMOUNT_RE = r"[+-]?(?:\d{1,3}(?:,\d{2,3})+|\d+)(?:\.\d{1,2})?"
GSTIN_RE = r"([0-9A-Z]{15})"


def normalize_text(text: str) -> str:
    """Normalize PDF text without removing line boundaries used by the parser."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\u00a0", " ").replace("\u200b", "")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def extract_pdf_text(pdf_path: str | Path) -> str:
    with pdfplumber.open(pdf_path) as pdf:
        return normalize_text("\n".join(page.extract_text() or "" for page in pdf.pages))


def _parse_amount(value: str | None) -> float | None:
    if value is None:
        return None
    cleaned = value.replace(",", "").replace("₹", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return None


def _find_amount(text: str, labels: Iterable[str]) -> float | None:
    label_pattern = "|".join(re.escape(label) for label in labels)
    match = re.search(
        rf"(?:{label_pattern})\s*[:\-]?\s*(?:₹|Rs\.?|INR)?\s*"
        rf"(?:\d+(?:\.\d+)?\s*%\s*)?(?<!\d)({AMOUNT_RE})(?!\d|\s*%)",
        text,
        flags=re.IGNORECASE,
    )
    return _parse_amount(match.group(1)) if match else None


def _find_first(text: str, patterns: Iterable[str], flags: int = re.IGNORECASE) -> str | None:
    for pattern in patterns:
        match = re.search(pattern, text, flags=flags)
        if match:
            return match.group(1).strip()
    return None


def _find_explicit_rate(text: str) -> float | None:
    match = re.search(
        r"\b(?:IGST|GST\s*Rate)\s*(?:@\s*)?(\d+(?:\.\d+)?)\s*%",
        text,
        flags=re.IGNORECASE,
    )
    return float(match.group(1)) / 100 if match else None


def _parse_date(text: str) -> date | None:
    patterns = (
        r"\b(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]{3,9})\s*['’]?\s*(\d{4})\b",
        r"\b(\d{1,2})[/-](\d{1,2})[/-](\d{4})\b",
        r"\b(\d{4})[/-](\d{1,2})[/-](\d{1,2})\b",
    )
    for index, pattern in enumerate(patterns):
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if not match:
            continue
        try:
            if index == 0:
                day, month_name, year = match.groups()
                month = MONTH_NAMES.get(month_name.lower())
                if month is None:
                    continue
                return date(int(year), month, int(day))
            if index == 1:
                day, month, year = match.groups()
                return date(int(year), int(month), int(day))
            year, month, day = match.groups()
            return date(int(year), int(month), int(day))
        except ValueError:
            continue
    return None


def _parse_invoice_number(text: str) -> str | None:
    raw = _find_first(
        text,
        (r"\b(TE\s*/\s*Del\s*/\s*\d{4}\s*-?\s*\d{2}\s*/\s*\d+)\b",
         r"\b([A-Z]{2,8}\s*/\s*[A-Za-z]{2,12}\s*/\s*\d{4}\s*-?\s*\d{2}\s*/\s*\d+)\b"),
    )
    if not raw:
        return None
    compact = re.sub(r"\s+", "", raw)
    match = re.match(r"TE/Del/(\d{4})-?(\d{2})/(\d+)$", compact, flags=re.IGNORECASE)
    if match:
        year4, year2, number = match.groups()
        return f"TE/Del/{year4[-2:]}-{year2}/{number}"
    return compact


def _parse_hsn(text: str) -> str | None:
    # In these PDFs the HSN is a separate table column. pdfplumber may emit it
    # before or after the line-item amount, so first inspect the table region
    # between the HSN header and the tax summary.
    header = re.search(r"\bHSN\s*/?\s*(?:SSC|SAC)?\s*Code\b", text, flags=re.IGNORECASE)
    if header:
        table_text = text[header.end():]
        table_text = re.split(r"Total Amount Before Tax", table_text, maxsplit=1, flags=re.IGNORECASE)[0]
        candidates = re.findall(r"(?<!\d)(\d{4,8})(?!\d)", table_text)
        for candidate in candidates:
            if len(candidate) == 6:
                return candidate
        if candidates:
            return candidates[0]

    value = _find_first(
        text,
        (r"\bHSN(?:/SAC)?\s*(?:Code)?\s*[:\-]?\s*(\d{4,8})\b",
         rf"^\s*(\d{{4,8}})\s+(?:₹|Rs\.?|INR)?\s*{AMOUNT_RE}\s*$",
         r"^\s*(\d{4,8})\s*$"),
        flags=re.IGNORECASE | re.MULTILINE,
    )
    return value


def _parse_party_name(text: str) -> str | None:
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    for index, line in enumerate(lines):
        inline = re.search(r"^To\s*,\s*(.*)$", line, flags=re.IGNORECASE)
        if inline and inline.group(1).strip():
            candidate = inline.group(1).strip()
            if not re.match(r"Address\s*:", candidate, flags=re.IGNORECASE):
                return candidate.rstrip(".")
        if re.search(r"^To\s*,?\s*$", line, flags=re.IGNORECASE):
            for candidate in lines[index + 1: index + 6]:
                if re.match(
                    r"(?:Address|GSTIN|State\s+Code|Contact\s+No)\b",
                    candidate,
                    flags=re.IGNORECASE,
                ):
                    break
                return candidate.rstrip(".")
    return None


def _add_warning(warnings: list[str], message: str) -> None:
    if message not in warnings:
        warnings.append(message)


def extract_invoice_data(pdf_path: str | Path | None = None, *, text: str | None = None) -> dict:
    """Return a normalized invoice record with non-fatal validation warnings.

    ``text`` is supported for deterministic tests and debugging. Production calls
    should pass ``pdf_path``.
    """
    if text is None:
        if pdf_path is None:
            raise ValueError("Either pdf_path or text must be provided")
        text = extract_pdf_text(pdf_path)
    else:
        text = normalize_text(text)

    warnings: list[str] = []
    invoice_date = _parse_date(text)
    invoice_no = _parse_invoice_number(text)
    hsn = _parse_hsn(text)
    buyer_gstin = _find_first(
        text,
        (rf"GSTIN\s*(?:No\.?|Number)?\s*[:\-]?\s*{GSTIN_RE}",
         rf"GST\s*IN\s*[:\-]?\s*{GSTIN_RE}"),
    )
    party_name = _parse_party_name(text)

    taxable_amount = _find_amount(text, ("Total Amount Before Tax (GST)", "Total Amount Before Tax", "Taxable Amount"))
    cgst_raw = _find_amount(text, ("CSGT", "CGST"))
    sgst_raw = _find_amount(text, ("SGST",))
    igst_raw = _find_amount(text, ("IGST",))
    total = _find_amount(text, ("Total with Tax", "Total Amount After Tax", "Grand Total"))

    if not invoice_date:
        _add_warning(warnings, "Date could not be extracted")
    if not invoice_no:
        _add_warning(warnings, "Invoice number could not be extracted")
    if not hsn:
        _add_warning(warnings, "HSN/SAC could not be extracted")
    if not buyer_gstin or not re.fullmatch(r"[0-9A-Z]{15}", buyer_gstin):
        _add_warning(warnings, "Buyer GSTIN is missing or invalid")
        buyer_gstin = buyer_gstin or None
    if not party_name:
        _add_warning(warnings, "Party name could not be extracted")
    if taxable_amount is None:
        _add_warning(warnings, "Taxable amount could not be extracted")
    if total is None:
        _add_warning(warnings, "Invoice total could not be extracted")

    state_code = buyer_gstin[:2] if buyer_gstin else None
    is_intra = state_code == SELLER_STATE_CODE if state_code else None

    if is_intra is True:
        inter_state = None
        intra_state = taxable_amount
        igst = 0.0
        sgst = sgst_raw
        cgst = cgst_raw
        if sgst_raw is None:
            _add_warning(warnings, "SGST could not be extracted for an intra-state invoice")
        if cgst_raw is None:
            _add_warning(warnings, "CGST could not be extracted for an intra-state invoice")
    elif is_intra is False:
        inter_state = taxable_amount
        intra_state = None
        igst = igst_raw
        sgst = 0.0
        cgst = 0.0
        if igst_raw is None:
            _add_warning(warnings, "IGST could not be extracted for an inter-state invoice")
    else:
        inter_state = None
        intra_state = None
        igst = igst_raw
        sgst = sgst_raw
        cgst = cgst_raw

    tax_values = [value for value in (cgst_raw, sgst_raw, igst_raw) if value is not None]
    derived_rate = round(sum(tax_values) / taxable_amount, 4) if taxable_amount and tax_values else None
    explicit_rate = _find_explicit_rate(text)
    rate = explicit_rate if explicit_rate is not None else derived_rate
    if explicit_rate is not None and derived_rate is not None and abs(explicit_rate - derived_rate) > 0.005:
        _add_warning(
            warnings,
            f"Explicit tax rate {explicit_rate:.2%} does not match calculated rate {derived_rate:.2%}",
        )
    if taxable_amount is not None and total is not None and tax_values:
        expected_total = taxable_amount + sum(tax_values)
        if abs(expected_total - total) > 0.02:
            _add_warning(
                warnings,
                f"Printed total {total:.2f} does not reconcile with taxable amount and tax ({expected_total:.2f})",
            )

    return {
        "Month": invoice_date.strftime("%B") if invoice_date else None,
        "Date": invoice_date,
        "HSN": hsn,
        "GSTIN": buyer_gstin,
        "Invoice No.": invoice_no,
        "Party Name": party_name,
        "Rate": rate,
        "Inter State": inter_state,
        "Intra State": intra_state,
        "IGST": igst,
        "SGST": sgst,
        "CGST": cgst,
        "Total": total,
        "warnings": warnings,
    }


if __name__ == "__main__":
    import json
    import sys

    data = extract_invoice_data(sys.argv[1])
    data["Date"] = data["Date"].isoformat() if data["Date"] else None
    print(json.dumps(data, indent=2))
