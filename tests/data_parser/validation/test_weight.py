from decimal import Decimal
import pytest

from core.data_parser.raw_row import RawInvoiceRow
from core.data_parser.validation import validate_data, DataValidationError


def test_weight_integrity_unpaired_empty_string():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_net=Decimal("10.0"), col_gross=None, row_num=5)
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_net": "C", "col_gross": "D"}
    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="integrity")
    assert "Row 5: Missing Gross Weight (Net = 10.00)" in str(exc_info.value)


def test_weight_integrity_both_empty():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_net=None, col_gross=None, row_num=5)
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_net": "C", "col_gross": "D"}
    validate_data(data, "Table 1", column_mapping, phase="integrity")


def test_weight_integrity_invalid_positivity():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_net=Decimal("10.0"), col_gross=Decimal("9.0"), row_num=6)
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_net": "C", "col_gross": "D"}
    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="integrity")
    assert "Row 6: Gross <= Net (Net = 10.00, Gross = 9.00)" in str(exc_info.value)
