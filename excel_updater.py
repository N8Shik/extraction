"""Insert normalized invoice records into the GST month-block workbook."""

from __future__ import annotations

from copy import copy
from datetime import date, datetime
from pathlib import Path
import re

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection
from openpyxl.utils import get_column_letter


COLUMNS = [
    "Month", "Date", "HSN", "GSTIN", "Invoice No.", "Party Name", "Rate",
    "Inter State", "Intra State", "IGST", "SGST", "CGST", "Total",
]
MONTH_ORDER = [
    "April", "May", "June", "July", "August", "September", "October",
    "November", "December", "January", "February", "March",
]

FIELD_KEYS = {
    "month": "Month",
    "date": "Date",
    "hsn": "HSN",
    "gstin": "GSTIN",
    "invoice_no": "Invoice No.",
    "party_name": "Party Name",
    "rate": "Rate",
    "inter_state": "Inter State",
    "intra_state": "Intra State",
    "igst": "IGST",
    "sgst": "SGST",
    "cgst": "CGST",
    "total": "Total",
}

HEADER_ALIASES = {
    "month": {"month", "monnth"},
    "date": {"date", "invoicedate"},
    "hsn": {"hsn", "hsnsac", "hsncode", "sac"},
    "gstin": {"gstin", "gstinno", "gstinnumber"},
    "invoice_no": {"invoiceno", "invoicenumber", "invoicenum"},
    "party_name": {"partyname", "party", "buyername", "customername"},
    "rate": {"rate", "gstrate", "taxrate"},
    "inter_state": {"interstate", "interstateamount"},
    "intra_state": {"intrastate", "intrastateamount"},
    "igst": {"igst"},
    "sgst": {"sgst"},
    "cgst": {"cgst", "csgt"},
    "total": {"total", "invoicetotal", "grandtotal"},
}


def _normalize_label(value) -> str:
    if value is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(value).strip().lower())


def _header_mapping(ws, row: int) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        normalized = _normalize_label(ws.cell(row, col).value)
        if not normalized:
            continue
        for field, aliases in HEADER_ALIASES.items():
            if normalized in aliases and field not in mapping:
                mapping[field] = col
                break

    # The supplied workbook has a corrupted first Month header ("13").
    # If the remaining GST columns are clearly present, column A is Month.
    if "month" not in mapping and mapping.get("date") == 2 and 1 not in mapping.values():
        mapping["month"] = 1
    return mapping


def _is_header_row(ws, row: int) -> bool:
    mapping = _header_mapping(ws, row)
    return "date" in mapping and len(mapping) >= 5


def _canonicalize_headers(ws) -> None:
    for row in range(1, ws.max_row + 1):
        if not _is_header_row(ws, row):
            continue
        mapping = _header_mapping(ws, row)
        for field, col in mapping.items():
            ws.cell(row, col).value = FIELD_KEYS[field]


def _is_total_row(ws, row: int, mapping: dict[str, int]) -> bool:
    for col in (mapping.get("party_name"), mapping.get("total")):
        if not col:
            continue
        value = ws.cell(row, col).value
        if isinstance(value, str) and value.strip().lower().endswith("total"):
            return True
    return any(
        isinstance(ws.cell(row, col).value, str)
        and ws.cell(row, col).value.strip().lower().endswith(" total")
        for col in range(1, ws.max_column + 1)
    )


def _row_has_data(ws, row: int, mapping: dict[str, int]) -> bool:
    important_fields = ("date", "invoice_no", "party_name", "month")
    return any(mapping.get(field) and ws.cell(row, mapping[field]).value not in (None, "")
               for field in important_fields)


def _find_blocks(ws) -> list[dict]:
    """Find header/data/total blocks while tolerating header spelling errors."""
    blocks = []
    header_rows = [row for row in range(1, ws.max_row + 1) if _is_header_row(ws, row)]
    for index, header_row in enumerate(header_rows):
        mapping = _header_mapping(ws, header_row)
        next_header = header_rows[index + 1] if index + 1 < len(header_rows) else ws.max_row + 1
        data_start = header_row + 1
        rr = data_start
        total_row = None
        while rr < next_header:
            if _is_total_row(ws, rr, mapping):
                total_row = rr
                break
            if not _row_has_data(ws, rr, mapping):
                break
            rr += 1
        data_end = (total_row - 1) if total_row else (rr - 1)
        month_col = mapping.get("month", 1)
        month = None
        for row in range(data_start, data_end + 1):
            value = ws.cell(row, month_col).value
            if value not in (None, ""):
                month = str(value).strip()
                break
        blocks.append({
            "month": month,
            "header_row": header_row,
            "data_start": data_start,
            "data_end": data_end,
            "total_row": total_row,
            "mapping": mapping,
        })
    return blocks


def _existing_invoice_numbers(ws) -> set[str]:
    numbers: set[str] = set()
    for block in _find_blocks(ws):
        col = block["mapping"].get("invoice_no")
        if not col:
            continue
        for row in range(block["data_start"], block["data_end"] + 1):
            value = ws.cell(row, col).value
            if value not in (None, ""):
                numbers.add(str(value).strip())
    return numbers


def _record_value(record: dict, field: str):
    return record.get(FIELD_KEYS[field], record.get(field))


def _copy_cell_style(source, destination) -> None:
    destination.font = copy(source.font)
    destination.fill = copy(source.fill)
    destination.border = copy(source.border)
    destination.alignment = copy(source.alignment)
    destination.protection = copy(source.protection)
    destination.number_format = source.number_format


def _copy_row_style(ws, source_row: int, destination_row: int) -> None:
    if source_row < 1 or source_row > ws.max_row:
        return
    for col in range(1, ws.max_column + 1):
        _copy_cell_style(ws.cell(source_row, col), ws.cell(destination_row, col))
    if source_row in ws.row_dimensions:
        ws.row_dimensions[destination_row].height = ws.row_dimensions[source_row].height


def _write_data_row(ws, row: int, record: dict, mapping: dict[str, int]) -> None:
    values = {field: _record_value(record, field) for field in FIELD_KEYS}
    if isinstance(values["date"], datetime):
        values["date"] = values["date"].date()

    for field, value in values.items():
        col = mapping.get(field)
        if col:
            ws.cell(row, col).value = value

    date_col = mapping.get("date")
    if date_col:
        cell = ws.cell(row, date_col)
        if not cell.number_format or cell.number_format == "General":
            cell.number_format = "dd/mm/yyyy"

    rate_col = mapping.get("rate")
    if rate_col:
        cell = ws.cell(row, rate_col)
        if not cell.number_format or cell.number_format == "General":
            cell.number_format = "0.0%"


def _rewrite_total_row(ws, block: dict) -> None:
    total_row = block.get("total_row")
    if not total_row or block["data_end"] < block["data_start"]:
        return
    mapping = block["mapping"]
    month_col = mapping.get("month", 1)
    party_col = mapping.get("party_name", 6)
    month = block.get("month") or ws.cell(block["data_start"], month_col).value or "Month"
    ws.cell(total_row, party_col).value = f"{month} Total"
    for field in ("inter_state", "intra_state", "igst", "sgst", "cgst", "total"):
        col = mapping.get(field)
        if not col:
            continue
        letter = get_column_letter(col)
        ws.cell(total_row, col).value = (
            f"=SUM({letter}{block['data_start']}:{letter}{block['data_end']})"
        )


def _default_mapping() -> dict[str, int]:
    return {field: index for index, field in enumerate(FIELD_KEYS, start=1)}


def _style_new_header(ws, row: int, mapping: dict[str, int], source_row: int | None) -> None:
    for field, col in mapping.items():
        if source_row:
            _copy_cell_style(ws.cell(source_row, col), ws.cell(row, col))
        cell = ws.cell(row, col)
        cell.value = FIELD_KEYS[field]
        if not source_row:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")
            cell.border = Border(bottom=openpyxl.styles.Side(style="thin"))


def _new_block_at_end(ws, month: str, mapping: dict[str, int], source_header_row: int | None,
                      source_data_row: int | None, source_total_row: int | None) -> tuple[int, int, int]:
    sheet_is_blank = ws.max_row == 1 and all(ws.cell(1, col).value in (None, "") for col in range(1, ws.max_column + 1))
    if sheet_is_blank:
        header_row = 1
    else:
        header_row = ws.max_row + 1
        if any(ws.cell(ws.max_row, col).value not in (None, "") for col in range(1, ws.max_column + 1)):
            header_row += 1

    data_row = header_row + 1
    total_row = data_row + 1
    if source_header_row:
        _copy_row_style(ws, source_header_row, header_row)
    if source_data_row:
        _copy_row_style(ws, source_data_row, data_row)
    if source_total_row:
        _copy_row_style(ws, source_total_row, total_row)
    _style_new_header(ws, header_row, mapping, source_header_row)
    ws.cell(data_row, mapping.get("month", 1)).value = month
    ws.cell(total_row, mapping.get("party_name", 6)).value = f"{month} Total"
    return header_row, data_row, total_row


def _make_total_block(ws, header_row: int, data_row: int, total_row: int, mapping: dict[str, int]) -> dict:
    return {
        "month": ws.cell(data_row, mapping.get("month", 1)).value,
        "header_row": header_row,
        "data_start": data_row,
        "data_end": data_row,
        "total_row": total_row,
        "mapping": mapping,
    }


def update_workbook(records: list[dict], existing_path: str | None = None,
                    output_path: str = "gst_working_updated.xlsx") -> tuple[str, list[dict]]:
    """Update a workbook once for a batch and return a per-invoice operation log."""
    if existing_path:
        workbook = openpyxl.load_workbook(existing_path)
        worksheet = workbook.active
        _canonicalize_headers(worksheet)
    else:
        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "Sheet1"

    blocks = _find_blocks(worksheet)
    mapping = blocks[0]["mapping"] if blocks else _default_mapping()
    for field, col in _default_mapping().items():
        mapping.setdefault(field, col)

    source_header = blocks[0]["header_row"] if blocks else None
    source_data = blocks[0]["data_start"] if blocks and blocks[0]["data_end"] >= blocks[0]["data_start"] else None
    source_total = blocks[0]["total_row"] if blocks else None
    existing_numbers = _existing_invoice_numbers(worksheet)
    log: list[dict] = []

    for record in records:
        invoice_no = _record_value(record, "invoice_no")
        month = _record_value(record, "month")
        warnings = list(record.get("warnings", []))
        if not month or not invoice_no:
            log.append({"invoice": invoice_no, "status": "skipped: missing month/invoice number", "warnings": warnings})
            continue
        if str(invoice_no).strip() in existing_numbers:
            log.append({"invoice": invoice_no, "status": "skipped: duplicate, already in sheet", "warnings": warnings})
            continue

        blocks = _find_blocks(worksheet)
        target = next((block for block in blocks if str(block.get("month")).strip().lower() == str(month).strip().lower()), None)
        if target and target["total_row"]:
            insert_at = target["total_row"]
            source_row = target["data_end"] if target["data_end"] >= target["data_start"] else target["header_row"]
            worksheet.insert_rows(insert_at, amount=1)
            _copy_row_style(worksheet, source_row, insert_at)
            _write_data_row(worksheet, insert_at, record, target["mapping"])
            status = "added to existing month block"
        else:
            header_row, data_row, total_row = _new_block_at_end(
                worksheet, str(month), mapping, source_header, source_data, source_total
            )
            _write_data_row(worksheet, data_row, record, mapping)
            target = _make_total_block(worksheet, header_row, data_row, total_row, mapping)
            status = "created new month block"

        existing_numbers.add(str(invoice_no).strip())
        log.append({"invoice": invoice_no, "status": status, "warnings": warnings})

    _canonicalize_headers(worksheet)
    for block in _find_blocks(worksheet):
        _rewrite_total_row(worksheet, block)

    output_path = str(Path(output_path))
    workbook.save(output_path)
    return output_path, log
