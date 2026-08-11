from __future__ import annotations

import os
import tempfile
from datetime import date, datetime

import streamlit as st

from excel_updater import update_workbook
from extractor import extract_invoice_data


st.set_page_config(page_title="Invoice → GST Working Sheet", page_icon="🧾", layout="wide")
st.title("🧾 Invoice → GST Working Sheet")
st.caption(
    "Upload text-based invoice PDFs and optionally your existing GST workbook. "
    "Review extracted values, then download the updated workbook."
)


def _serializable_record(record: dict) -> dict:
    result = dict(record)
    if isinstance(result.get("Date"), (date, datetime)):
        result["Date"] = result["Date"].isoformat()
    return result


def _review_rows(records: list[dict]) -> list[dict]:
    fields = [
        "Month", "Date", "HSN", "GSTIN", "Invoice No.", "Party Name", "Rate",
        "Inter State", "Intra State", "IGST", "SGST", "CGST", "Total",
    ]
    rows = []
    for record in records:
        row = {field: record.get(field) for field in fields}
        row["Source file"] = record.get("_source_file", "")
        row["Warnings"] = "; ".join(record.get("warnings", []))
        rows.append(row)
    return rows


def _edited_records(records: list[dict], edited_rows) -> list[dict]:
    if hasattr(edited_rows, "to_dict"):
        rows = edited_rows.to_dict("records")
    else:
        rows = list(edited_rows)

    editable_fields = [
        "Month", "Date", "HSN", "GSTIN", "Invoice No.", "Party Name", "Rate",
        "Inter State", "Intra State", "IGST", "SGST", "CGST", "Total",
    ]
    output = []
    for original, row in zip(records, rows):
        updated = dict(original)
        for field in editable_fields:
            value = row.get(field)
            if isinstance(value, float) and value != value:  # pandas NaN, if returned
                value = None
            if field == "Date" and isinstance(value, datetime):
                value = value.date()
            if field == "Rate" and isinstance(value, (int, float)) and value > 1:
                value = value / 100
            updated[field] = value
        output.append(updated)
    return output


pdf_files = st.file_uploader("Invoice PDF(s)", type="pdf", accept_multiple_files=True)
xlsx_file = st.file_uploader(
    "Existing GST Working file (optional — leave empty to create a new one)",
    type=["xlsx", "xlsm"],
)

if st.button("Extract invoices", type="primary", disabled=not pdf_files):
    records, extract_errors = [], []
    with tempfile.TemporaryDirectory() as tmp:
        for uploaded in pdf_files:
            safe_name = os.path.basename(uploaded.name)
            path = os.path.join(tmp, safe_name)
            with open(path, "wb") as output:
                output.write(uploaded.getbuffer())
            try:
                record = extract_invoice_data(path)
                record["_source_file"] = safe_name
                records.append(record)
            except Exception as error:  # one malformed PDF should not stop the batch
                extract_errors.append((safe_name, str(error)))

    st.session_state.invoice_records = records
    st.session_state.extract_errors = extract_errors
    st.session_state.existing_workbook = xlsx_file.getvalue() if xlsx_file else None
    st.session_state.generated_workbook = None

records = st.session_state.get("invoice_records", [])
extract_errors = st.session_state.get("extract_errors", [])

if extract_errors:
    st.subheader("Extraction errors")
    for filename, error in extract_errors:
        st.error(f"{filename}: {error}")

if records:
    st.subheader("Review extracted values")
    st.info("Cells are editable. Warnings are advisory; check them before exporting.")
    edited = st.data_editor(
        _review_rows(records),
        key="review_editor",
        hide_index=True,
        num_rows="fixed",
        use_container_width=True,
        disabled=["Source file", "Warnings"],
        column_config={
            "Rate": st.column_config.NumberColumn(
                "Rate",
                format="0.0%",
                min_value=0.0,
                max_value=1.0,
            ),
        },
    )

    with st.expander("Raw extracted records"):
        for record in records:
            st.json(_serializable_record(record))

    if st.button("Generate updated workbook"):
        reviewed_records = _edited_records(records, edited)
        with tempfile.TemporaryDirectory() as tmp:
            existing_path = None
            existing_bytes = st.session_state.get("existing_workbook")
            if existing_bytes:
                existing_path = os.path.join(tmp, "existing_workbook.xlsx")
                with open(existing_path, "wb") as output:
                    output.write(existing_bytes)

            output_path = os.path.join(tmp, "GST_Working_updated.xlsx")
            _, log = update_workbook(
                reviewed_records,
                existing_path=existing_path,
                output_path=output_path,
            )
            with open(output_path, "rb") as output:
                st.session_state.generated_workbook = output.read()
            st.session_state.operation_log = log

if st.session_state.get("generated_workbook"):
    st.subheader("Result")
    for entry in st.session_state.get("operation_log", []):
        warnings = entry.get("warnings", [])
        icon = "✅" if entry["status"].startswith(("added", "created")) else "⚠️"
        st.write(f"{icon} **{entry.get('invoice')}** — {entry['status']}")
        for warning in warnings:
            st.warning(f"{entry.get('invoice')}: {warning}")

    st.download_button(
        "⬇️ Download updated workbook",
        data=st.session_state.generated_workbook,
        file_name=f"GST_Working_updated_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

st.divider()
st.caption(
    "The extractor currently targets text-based THE EVENTORS invoices. "
    "Scanned PDFs will need an OCR fallback in a later iteration."
)
