from datetime import date

from extractor import extract_invoice_data


INVOICE_TEXT = """
Invoice No.: TE/Del/2026- 27/175
13th May' 2026
To,
M/s AVM Healthcare Products Pvt. Ltd.
GSTIN No.: 07AABCA1500D1ZM
HSN/SAC: 998596
998596 8,500.00
Total Amount Before Tax (GST): ₹ 8,500.00
CGST 765.00
SGST 765.00
Total with Tax 10,030.00
"""


def test_extracts_date_without_timestamp_and_preserves_printed_amounts():
    record = extract_invoice_data(text=INVOICE_TEXT)

    assert record["Date"] == date(2026, 5, 13)
    assert record["Invoice No."] == "TE/Del/26-27/175"
    assert record["HSN"] == "998596"
    assert record["GSTIN"] == "07AABCA1500D1ZM"
    assert record["Inter State"] is None
    assert record["Intra State"] == 8500
    assert record["IGST"] == 0
    assert record["CGST"] == 765
    assert record["SGST"] == 765
    assert record["Total"] == 10030
    assert not record["warnings"]


def test_supports_numeric_date_and_inter_state_invoice():
    text = """
    Invoice Number: TE/Del/2026-27/201
    Date: 14/05/2026
    To, M/s Example Healthcare
    GSTIN: 24AAGCB1937Q1ZC
    HSN/SSC Code
    998596
    Total Amount Before Tax 23,686.50
    IGST 4,263.57
    Total Amount After Tax 27,950.07
    """
    record = extract_invoice_data(text=text)

    assert record["Date"] == date(2026, 5, 14)
    assert record["Party Name"] == "M/s Example Healthcare"
    assert record["HSN"] == "998596"
    assert record["Inter State"] == 23686.50
    assert record["Intra State"] is None
    assert record["IGST"] == 4263.57
    assert record["Total"] == 27950.07


def test_skips_rate_token_before_igst_amount():
    record = extract_invoice_data(text="""
        Invoice No. TE/Del/2026-27/172
        25th April 2026
        To,
        BIOKINDLE LIFESCIENCES PRIVATE LIMITED
        GSTIN No.: 24AAGCB1937QIZC
        HSN/SSC Code
        998596
        Total Amount Before Tax 35,000
        IGST 18% 6,300
        Total with Tax 41,300
    """)

    assert record["Party Name"] == "BIOKINDLE LIFESCIENCES PRIVATE LIMITED"
    assert record["HSN"] == "998596"
    assert record["IGST"] == 6300
    assert record["Rate"] == 0.18
    assert not any("reconcile" in warning for warning in record["warnings"])


def test_supports_indian_amount_grouping_and_blank_igst_rate_label():
    record = extract_invoice_data(text="""
        Invoice No. TE/Del/2026-27/177
        27th May 2026
        To,
        M/s QUINCE LIFESCIENCES PRIVATE LIMITED
        GSTIN No.: 07AAACQ3111B1Z8
        HSN/SSC Code
        998596
        Total Amount Before Tax 1,07,000
        CGST 9,630
        SGST 9,630
        IGST 18%
        Total with Tax 1,26,260
    """)

    assert record["Intra State"] == 107000
    assert record["IGST"] == 0
    assert record["CGST"] == 9630
    assert record["SGST"] == 9630
    assert record["Total"] == 126260
    assert record["Rate"] == 0.18
    assert not record["warnings"]


def test_missing_gstin_is_warned_and_not_misclassified_as_inter_state():
    record = extract_invoice_data(text="""
        Invoice No. TE/Del/2026-27/202
        14th May 2026
        Total Amount Before Tax 1000
        Total with Tax 1180
    """)

    assert record["GSTIN"] is None
    assert record["Inter State"] is None
    assert record["Intra State"] is None
    assert any("GSTIN" in warning for warning in record["warnings"])
