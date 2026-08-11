from datetime import date

from openpyxl import load_workbook

from excel_updater import update_workbook


ROOT = "GST_Working_2026-27_demo_output.xlsx"


def record(invoice_no="TE/Del/26-27/183", month="May"):
    return {
        "Month": month,
        "Date": date(2026, 5, 31),
        "HSN": "998596",
        "GSTIN": "24AAGCB1937Q1ZC",
        "Invoice No.": invoice_no,
        "Party Name": "M/s Test Healthcare",
        "Rate": 0.18,
        "Inter State": 900.0,
        "Intra State": None,
        "IGST": 162.0,
        "SGST": 0.0,
        "CGST": 0.0,
        "Total": 1062.0,
        "warnings": [],
    }


def test_existing_workbook_repairs_headers_and_keeps_printed_row_values(tmp_path):
    output = tmp_path / "updated.xlsx"
    _, log = update_workbook([record()], existing_path=ROOT, output_path=output)

    assert log[0]["status"] == "added to existing month block"
    workbook = load_workbook(output, data_only=False)
    sheet = workbook.active

    assert sheet["A1"].value == "Month"
    assert sheet["A12"].value == "Month"
    assert sheet["J22"].value == 162
    assert sheet["M22"].value == 1062
    assert not str(sheet["M22"].value).startswith("=")
    assert sheet["M23"].value == "=SUM(M13:M22)"
    assert sheet["B22"].value.date() == date(2026, 5, 31)
    assert "yy" in sheet["B22"].number_format.lower()
    assert sheet["A22"].border.left.style == sheet["A21"].border.left.style


def test_new_workbook_has_no_empty_starter_header_and_has_date_format(tmp_path):
    output = tmp_path / "new.xlsx"
    update_workbook([record(month="June")], output_path=output)

    workbook = load_workbook(output, data_only=False)
    sheet = workbook.active
    assert sheet["A1"].value == "Month"
    assert sheet["A2"].value == "June"
    assert sheet["B2"].value.date() == date(2026, 5, 31)
    assert "yy" in sheet["B2"].number_format.lower()
    assert "h" not in sheet["B2"].number_format.lower()
    assert "%" in sheet["G2"].number_format
    assert sheet["M3"].value == "=SUM(M2:M2)"


def test_duplicate_invoice_is_skipped(tmp_path):
    output = tmp_path / "updated.xlsx"
    _, log = update_workbook([record("TE/Del/26-27/175")], existing_path=ROOT, output_path=output)

    assert log[0]["status"].startswith("skipped: duplicate")
