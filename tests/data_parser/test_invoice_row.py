from datetime import date
from decimal import Decimal
import pytest
from pydantic import ValidationError

from core.data_parser.raw_row import RawInvoiceRow
from core.models.invoice_row import DECIMAL_FIELDS, InvoiceRow


def test_invoice_row_defaults_non_optional():
    row = InvoiceRow()

    assert row.col_po == ""
    assert row.col_pallet_no == ""
    assert row.col_cbm_raw == ""
    assert row.col_qty_pcs == 0
    assert row.col_pallet_count == 0
    assert row.col_qty_header == 0
    assert row.row_num == 0

    for field_name in DECIMAL_FIELDS:
        assert getattr(row, field_name) == Decimal(0)

    assert row.col_inv_date is None
    assert row.col_production_date is None
    assert row.col_date_recipt is None


def test_invoice_row_date_parsing_and_serialization():
    row = InvoiceRow.model_validate({
        "col_po": "PO-1",
        "col_inv_date": "2026-01-27",
        "col_date_recipt": "2026-01-27 00:00:00",
        "_row_num": 12,
    })

    assert row.col_inv_date == date(2026, 1, 27)
    assert row.col_date_recipt == date(2026, 1, 27)
    assert row.col_production_date is None
    assert row.row_num == 12

    dumped = row.model_dump(by_alias=True, exclude_none=True)
    assert dumped["_row_num"] == 12
    assert "row_num" not in dumped
    assert dumped["col_inv_date"] == date(2026, 1, 27)
    assert "col_production_date" not in dumped

    restored = InvoiceRow.model_validate(dumped)
    assert restored == row


def test_invoice_row_rejects_none_and_unclean_values():
    with pytest.raises(ValidationError):
        InvoiceRow(col_po=None)  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        InvoiceRow(col_qty_pcs=None)  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        InvoiceRow(col_amount=None)  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        InvoiceRow(col_amount="$1,234.50")  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        InvoiceRow(col_qty_sf="nan")  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        InvoiceRow(col_pallet_count="1-19")  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        InvoiceRow(col_inv_date="not-a-date")  # type: ignore[arg-type]


def test_raw_invoice_row_preserves_none_and_finalizes():
    raw = RawInvoiceRow(
        col_po="PO-99",
        col_pallet_no="1-19",
        col_pallet_count=1,
        col_cbm_raw="1x2x3",
        col_cbm=Decimal("6.0"),
        col_inv_date=date(2026, 2, 1),
        row_num=7,
    )

    assert raw.col_qty_sf is None
    assert raw.col_desc is None
    assert raw.col_production_date is None

    finalized = raw.to_invoice_row()
    assert isinstance(finalized, InvoiceRow)
    assert finalized.col_po == "PO-99"
    assert finalized.col_pallet_no == "1-19"
    assert finalized.col_pallet_count == 1
    assert finalized.col_cbm_raw == "1x2x3"
    assert finalized.col_cbm == Decimal("6.0")
    assert finalized.col_qty_sf == Decimal(0)
    assert finalized.col_desc == ""
    assert finalized.col_inv_date == date(2026, 2, 1)
    assert finalized.col_production_date is None
    assert finalized.row_num == 7
