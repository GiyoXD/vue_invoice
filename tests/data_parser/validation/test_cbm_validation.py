from decimal import Decimal
import pytest

from core.data_parser.raw_row import RawInvoiceRow
from core.data_parser.validation import validate_data, DataValidationError


def test_integrity_phase_rejects_cbm_without_basis():
    # Row 1 has CBM but missing basis -> should raise hard DataValidationError in integrity phase
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=None, col_cbm=Decimal("2.5"), row_num=5),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_qty_pcs=50, col_cbm=None, row_num=6),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_cbm": "D"}
    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="integrity")
    assert "Row 5: Has CBM (2.5000) but missing or zero col_qty_pcs" in str(exc_info.value)
    assert exc_info.value.bypassable_kinds == frozenset()

    with pytest.raises(DataValidationError) as exc_bypass:
        validate_data(data, "Table 1", column_mapping, phase="integrity", ignore_cbm_warning=True)
    assert exc_bypass.value.bypassable_kinds == frozenset()


def test_cbm_pcs_proportion_orphaned_row():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=100, col_cbm=Decimal("0"), row_num=12),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_qty_pcs=0, col_cbm=Decimal("1.5"), row_num=13),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_cbm": "D"}

    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="cbm_proportion")
    assert "Row 12: Zero CBM (100pcs)" in str(exc_info.value)

    # With ignore_cbm_warning=True, it should pass
    validate_data(data, "Table 1", column_mapping, phase="cbm_proportion", ignore_cbm_warning=True)


def test_cbm_pcs_proportion_monotonicity_violation():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=100, col_cbm=Decimal("1.0"), row_num=14),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_qty_pcs=50, col_cbm=Decimal("2.0"), row_num=15),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_cbm": "D"}

    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="cbm_proportion")
    assert "Row 14 & 15: Qty/CBM wrong (100pcs=1.00, 50pcs=2.00, discrepancy 1.00 CBM)" in str(exc_info.value)

    # With ignore_cbm_warning=True, it should pass
    validate_data(data, "Table 1", column_mapping, phase="cbm_proportion", ignore_cbm_warning=True)


def test_cbm_pcs_proportion_monotonicity_tolerance():
    data_valid = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=100, col_cbm=Decimal("1.95"), row_num=14),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_qty_pcs=50, col_cbm=Decimal("2.0"), row_num=15),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_cbm": "D"}
    validate_data(data_valid, "Table 1", column_mapping, phase="cbm_proportion")

    data_invalid = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=100, col_cbm=Decimal("1.93"), row_num=14),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_qty_pcs=50, col_cbm=Decimal("2.0"), row_num=15),
    ]
    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data_invalid, "Table 1", column_mapping, phase="cbm_proportion")
    assert "Qty/CBM wrong" in str(exc_info.value)


def test_cbm_pcs_proportion_abnormally_high_ratio():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=2, col_cbm=Decimal("1.5"), row_num=16)
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_cbm": "D"}

    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="cbm_proportion")
    assert "Row 16: High ratio (0.75 > 0.5)" in str(exc_info.value)

    validate_data(data, "Table 1", column_mapping, phase="cbm_proportion", ignore_cbm_warning=True)


def test_cbm_pcs_proportion_ratio_outliers():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=100, col_cbm=Decimal("10.0"), row_num=17),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_qty_pcs=100, col_cbm=Decimal("10.0"), row_num=18),
        RawInvoiceRow(col_po="PO1", col_item="ITEM3", col_qty_pcs=100, col_cbm=Decimal("10.0"), row_num=19),
        RawInvoiceRow(col_po="PO1", col_item="ITEM4", col_qty_pcs=10, col_cbm=Decimal("2.0"), row_num=20),
        RawInvoiceRow(col_po="PO1", col_item="ITEM5", col_qty_pcs=10, col_cbm=Decimal("0.05"), row_num=21),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_cbm": "D"}

    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="cbm_proportion")
    assert "Row 21: Outlier (0.00 vs median 0.10)" in str(exc_info.value)

    validate_data(data, "Table 1", column_mapping, phase="cbm_proportion", ignore_cbm_warning=True)


def test_cbm_pcs_proportion_valid_table():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_qty_pcs=10, col_cbm=Decimal("1.0")),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_qty_pcs=20, col_cbm=Decimal("2.0")),
        RawInvoiceRow(col_po="PO1", col_item="ITEM3", col_qty_pcs=30, col_cbm=Decimal("3.0")),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C", "col_cbm": "D"}
    validate_data(data, "Table 1", column_mapping, phase="cbm_proportion")
