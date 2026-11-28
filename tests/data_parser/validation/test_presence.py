from decimal import Decimal
from unittest.mock import MagicMock
import pytest
from openpyxl import Workbook

from core.data_parser.raw_row import RawInvoiceRow
from core.data_parser.validation import (
    validate_data,
    DataValidationError,
    validate_col_level_discount,
    validate_no_duplicate_amount_columns,
)


def test_validate_no_duplicate_amount_columns():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=1, column=1, value="P.O. No.")
    ws.cell(row=1, column=2, value="Amount")
    ws.cell(row=1, column=3, value="Quantity")

    validate_no_duplicate_amount_columns(ws, 1)

    ws.cell(row=1, column=4, value="Total value(USD)")

    with pytest.raises(DataValidationError) as exc_info:
        validate_no_duplicate_amount_columns(ws, 1)

    assert "Duplicate 'col_amount' columns detected" in str(exc_info.value)


def test_validate_no_duplicate_amount_columns_pattern_matching():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=1, column=1, value="Amount")
    ws.cell(row=2, column=1, value=123.45)

    ws.cell(row=1, column=2, value="Price")
    ws.cell(row=2, column=2, value=1.5)

    ws.cell(row=1, column=3, value="")
    ws.cell(row=2, column=3, value=456.78)

    with pytest.raises(DataValidationError) as exc_info:
        validate_no_duplicate_amount_columns(ws, 1)

    assert "Duplicate 'col_amount' columns detected" in str(exc_info.value)


def test_validate_no_duplicate_amount_columns_adjacent_heuristic():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=1, column=1, value="Amount")
    ws.cell(row=2, column=1, value=100.00)

    ws.cell(row=1, column=2, value="Price")
    ws.cell(row=2, column=2, value=1.5)

    ws.cell(row=1, column=3, value="")
    ws.cell(row=2, column=3, value=150.00)

    with pytest.raises(DataValidationError) as exc_info:
        validate_no_duplicate_amount_columns(ws, 1)

    assert "Duplicate 'col_amount' columns detected" in str(exc_info.value)


def test_validate_no_duplicate_amount_columns_unrecognized_header_with_round_floats():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=1, column=1, value="Amount")
    ws.cell(row=2, column=1, value=123.00)

    ws.cell(row=1, column=2, value="Price")
    ws.cell(row=2, column=2, value=1.5)

    ws.cell(row=1, column=3, value="")
    ws.cell(row=2, column=3, value=456.00)

    with pytest.raises(DataValidationError) as exc_info:
        validate_no_duplicate_amount_columns(ws, 1)

    assert "Duplicate 'col_amount' columns detected" in str(exc_info.value)


def test_validate_no_duplicate_amount_columns_ignores_mapped_columns():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=1, column=1, value="Amount")
    ws.cell(row=2, column=1, value=100.00)

    ws.cell(row=1, column=2, value="Net Weight")
    ws.cell(row=2, column=2, value=10.50)

    mapping = {
        "col_amount": "A",
        "col_net": "B",
    }

    validate_no_duplicate_amount_columns(ws, 1, column_mapping=mapping)


def test_validate_no_duplicate_amount_columns_ignores_unrecognized_named_column_when_alias_exists():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=3, column=1, value="金额")
    ws.cell(row=4, column=1, value=1234.56)

    ws.cell(row=3, column=2, value="Price")
    ws.cell(row=4, column=2, value=1.15)

    ws.cell(row=3, column=3, value="报关金额")
    ws.cell(row=4, column=3, value=7890.12)

    validate_no_duplicate_amount_columns(ws, 3)


def test_validate_col_level_discount():
    table_data = [
        RawInvoiceRow(col_po="PO1", col_level="A", row_num=1),
        RawInvoiceRow(col_po="PO2", col_level="折扣", row_num=2),
        RawInvoiceRow(col_po="PO3", col_level="B折扣", row_num=3),
    ]
    monitor = MagicMock()
    validate_col_level_discount(table_data, "Table 1", monitor=monitor)

    monitor.log_warning.assert_called_once()
    warning_msg = monitor.log_warning.call_args[0][0]
    assert "Warning: '折扣' (discount) detected in col_level on 2 row(s): row(s) 2, 3." in warning_msg
    assert "[Table 1]" in warning_msg


def test_validate_table_data_presence_po_item_zero():
    data = [
        RawInvoiceRow(
            col_po="0",
            col_item="0",
            col_qty_pcs=10,
            col_net=Decimal("100"),
            col_gross=Decimal("110"),
            col_cbm=Decimal("1.0"),
            row_num=1,
        )
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_net": "D", "col_gross": "E", "col_cbm": "F"}
    validate_data(data, "Table 1", column_mapping, phase="presence")


def test_validate_table_data_presence_all_rows_missing_val():
    column_mapping = {
        "col_po": "A",
        "col_item": "B",
        "col_qty_pcs": "C",
        "col_net": "D",
        "col_gross": "E",
        "col_cbm": "F",
        "col_qty_sf": "G",
        "col_unit_price": "H",
        "col_amount": "I",
    }
    # Row 2 missing sqft and unit price
    data = [
        RawInvoiceRow(col_po="PO1", col_item="Item1", col_qty_pcs=10, col_net=Decimal("100"), col_gross=Decimal("110"), col_cbm=Decimal("1.0"), col_qty_sf=Decimal("50"), col_unit_price=Decimal("5.5"), col_amount=Decimal("275"), row_num=1),
        RawInvoiceRow(col_po="PO2", col_item="Item2", col_qty_pcs=20, col_net=Decimal("200"), col_gross=Decimal("220"), col_cbm=Decimal("2.0"), col_qty_sf=None, col_unit_price=Decimal("0"), col_amount=Decimal("550"), row_num=2),
    ]
    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="presence")
    assert "Row 2: Missing or zero value for: col_qty_sf, col_unit_price" in str(exc_info.value)


def test_validate_table_data_presence_all_rows_missing_po_item():
    column_mapping = {
        "col_po": "A",
        "col_item": "B",
        "col_qty_pcs": "C",
        "col_net": "D",
        "col_gross": "E",
        "col_cbm": "F",
    }
    # Row 2 missing item
    data = [
        RawInvoiceRow(col_po="PO1", col_item="Item1", col_qty_pcs=10, col_net=Decimal("100"), col_gross=Decimal("110"), col_cbm=Decimal("1.0"), row_num=1),
        RawInvoiceRow(col_po="PO2", col_item="", col_qty_pcs=20, col_net=Decimal("200"), col_gross=Decimal("220"), col_cbm=Decimal("2.0"), row_num=2),
    ]
    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="presence")
    assert "Row 2: Missing or zero value for: col_item" in str(exc_info.value)


def test_validate_table_data_presence_cbm_dimension_string():
    column_mapping = {
        "col_po": "A",
        "col_item": "B",
        "col_qty_pcs": "C",
        "col_net": "D",
        "col_gross": "E",
        "col_cbm": "F",
    }
    data = [
        RawInvoiceRow(
            col_po="PO1",
            col_item="Item1",
            col_qty_pcs=10,
            col_net=Decimal("100"),
            col_gross=Decimal("110"),
            col_cbm_raw="2.2*1.8*0.4",
            row_num=1,
        )
    ]
    validate_data(data, "Table 1", column_mapping, phase="presence")
