from decimal import Decimal
from unittest.mock import MagicMock
import pytest

from core.data_parser import data_processor
from core.data_parser.raw_row import RawInvoiceRow
from core.data_parser.validation import validate_data, DataValidationError


def test_validate_data_runs_pallet_integrity():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_net=Decimal("10.0"), col_gross=Decimal("11.0"), col_pallet_count=1, col_pallet_id="01T26052605", row_num=10),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_net=Decimal("20.0"), col_gross=Decimal("21.0"), col_pallet_count=1, col_pallet_id="01T26052608", row_num=11),
        RawInvoiceRow(col_po="PO1", col_item="ITEM3", col_net=Decimal("30.0"), col_gross=Decimal("31.0"), col_pallet_count=1, col_pallet_id="01T26052605", row_num=12),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_net": "C", "col_gross": "D", "col_pallet_count": "E", "col_pallet_id": "F"}
    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="integrity")
    assert "Pallet ID '01T26052605' reappeared after gap" in str(exc_info.value)


def test_verify_pallet_integrity_valid():
    data = [
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052605", row_num=10),
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052608", row_num=11),
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052609", row_num=12),
        RawInvoiceRow(col_pallet_count=0, col_pallet_id="01T26052609", row_num=13),
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="02T26052306", row_num=14),
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="02T26052307", row_num=15),
        RawInvoiceRow(col_pallet_count=0, col_pallet_id="02T26052307", row_num=16),
    ]
    data_processor.verify_pallet_integrity(data)


def test_verify_pallet_integrity_invalid_transition():
    data = [
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052605", row_num=10),
        RawInvoiceRow(col_pallet_count=0, col_pallet_id="01T26052608", row_num=11),
    ]
    with pytest.raises(DataValidationError) as exc_info:
        data_processor.verify_pallet_integrity(data)
    assert "Row 11: Pallet ID changed to '01T26052608' but count is 0" in str(exc_info.value)


def test_verify_pallet_integrity_invalid_continuity():
    data = [
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052609", row_num=12),
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052609", row_num=13),
    ]
    with pytest.raises(DataValidationError) as exc_info:
        data_processor.verify_pallet_integrity(data)
    assert "Row 13: Pallet count is 1 but Pallet ID did not change ('01T26052609')" in str(exc_info.value)


def test_verify_pallet_integrity_missing_id():
    data = [
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="", row_num=10),
    ]
    with pytest.raises(DataValidationError) as exc_info:
        data_processor.verify_pallet_integrity(data)
    assert "Row 10: Pallet ID missing (count = 1)" in str(exc_info.value)


def test_verify_pallet_integrity_recurrence():
    data = [
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052605", row_num=10),
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052608", row_num=11),
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052605", row_num=12),
    ]
    with pytest.raises(DataValidationError) as exc_info:
        data_processor.verify_pallet_integrity(data)
    assert "Row 12: Pallet ID '01T26052605' reappeared after gap" in str(exc_info.value)


def test_verify_pallet_integrity_empty_rows():
    data = [
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052605", row_num=10),
        RawInvoiceRow(col_pallet_count=0, col_pallet_id="", row_num=11),  # completely empty
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052608", row_num=12),
    ]
    data_processor.verify_pallet_integrity(data)


def test_verify_pallet_integrity_spacer_row_continuation():
    data = [
        RawInvoiceRow(col_pallet_count=1, col_pallet_id="01T26052605", row_num=10),
        RawInvoiceRow(col_pallet_count=0, col_pallet_id="", row_num=11),  # spacer row
        RawInvoiceRow(col_pallet_count=0, col_pallet_id="01T26052605", row_num=12),  # continuation after spacer
    ]
    data_processor.verify_pallet_integrity(data)


def test_verify_pallet_metric_alignment_warning():
    data = [
        RawInvoiceRow(
            col_pallet_count=1,
            col_pallet_id="P01",
            col_net=Decimal("100.0"),
            col_gross=Decimal("110.0"),
            col_cbm=Decimal("1.5"),
            row_num=1,
        ),
        RawInvoiceRow(
            col_pallet_count=0,
            col_pallet_id="P01",
            col_net=Decimal("50.0"),
            col_gross=Decimal("55.0"),
            col_cbm=Decimal("0.75"),
            row_num=2,
        ),
        RawInvoiceRow(
            col_pallet_count=1,
            col_pallet_id="P02",
            col_net=None,
            col_gross=None,
            col_cbm=None,
            row_num=3,
        ),
        RawInvoiceRow(
            col_pallet_count=0,
            col_pallet_id="P02",
            col_net=Decimal("80.0"),
            col_gross=Decimal("88.0"),
            col_cbm=Decimal("2.0"),
            row_num=4,
        ),
        RawInvoiceRow(
            col_pallet_count=1,
            col_pallet_id="P03",
            col_net=Decimal("120.0"),
            col_gross=Decimal("130.0"),
            col_cbm=Decimal("2.5"),
            row_num=5,
        ),
        RawInvoiceRow(
            col_pallet_count=0,
            col_pallet_id="P03",
            col_net=None,
            col_gross=None,
            col_cbm=Decimal("0"),
            row_num=6,
        ),
    ]
    monitor = MagicMock()
    data_processor.verify_pallet_integrity(data, table_id_str="Table 1", monitor=monitor)

    # 3 misplaced metrics on row 2, and 3 misplaced metrics on row 4 = 6 warnings
    assert monitor.log_warning.call_count == 6

    warning_calls = [call_args[0][0] for call_args in monitor.log_warning.call_args_list]

    assert any("Row 2 (Pallet 'P01'): Net Weight (50.0) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg for msg in warning_calls)
    assert any("Row 2 (Pallet 'P01'): Gross Weight (55.0) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg for msg in warning_calls)
    assert any("Row 2 (Pallet 'P01'): CBM (0.75) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg for msg in warning_calls)

    assert any("Row 4 (Pallet 'P02'): Net Weight (80.0) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg for msg in warning_calls)
    assert any("Row 4 (Pallet 'P02'): Gross Weight (88.0) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg for msg in warning_calls)
    assert any("Row 4 (Pallet 'P02'): CBM (2.0) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg for msg in warning_calls)

    for msg in warning_calls:
        assert "[Table 1]" in msg
        assert "is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg


def test_verify_pallet_metric_alignment_without_pallet_id():
    data = [
        RawInvoiceRow(
            col_pallet_count=1,
            col_cbm=Decimal("1.5"),
            row_num=1,
        ),
        RawInvoiceRow(
            col_pallet_count=0,
            col_cbm=Decimal("0.75"),
            row_num=2,
        ),
    ]
    monitor = MagicMock()
    data_processor.verify_pallet_integrity(data, table_id_str="Table 1", monitor=monitor)

    # 1 skipping pallet ID validation warning + 1 alignment warning = 2 warnings
    assert monitor.log_warning.call_count == 2
    warning_calls = [call_args[0][0] for call_args in monitor.log_warning.call_args_list]

    assert any("[Pallet Pairing] col_pallet_id column not found in Table 1. Skipping pallet ID validation." in msg for msg in warning_calls)
    assert any("[Table 1] Row 2: CBM (0.75) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)." in msg for msg in warning_calls)
