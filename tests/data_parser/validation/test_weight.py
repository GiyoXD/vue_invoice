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


def test_weight_integrity_collects_all_tare_mismatches():
    data = [
        RawInvoiceRow(col_po="PO1", col_item="ITEM1", col_net=Decimal("10.0"), col_gross=Decimal("12.0"), row_num=10),
        RawInvoiceRow(col_po="PO1", col_item="ITEM2", col_net=Decimal("10.0"), col_gross=Decimal("15.0"), row_num=14),
        RawInvoiceRow(col_po="PO1", col_item="ITEM3", col_net=Decimal("20.0"), col_gross=Decimal("21.0"), row_num=18),
    ]
    column_mapping = {"col_po": "A", "col_item": "B", "col_net": "C", "col_gross": "D"}

    with pytest.raises(DataValidationError) as exc_info:
        validate_data(data, "Table 1", column_mapping, phase="integrity")

    err = exc_info.value
    assert err.bypassable_kinds == frozenset({"tare"})
    assert "Row 14: Tare mismatch" in str(err)
    assert "Row 18: Tare mismatch" in str(err)

    validate_data(data, "Table 1", column_mapping, phase="integrity", ignore_tare_warning=True)


def test_process_table_collects_tare_and_cbm_errors_together(tmp_path):
    from core.data_parser.pipeline import _process_table
    from core.utils.pipeline_monitor import PipelineMonitor

    # Row 11 & 13 have Qty/CBM monotonicity error (6pcs=0.08 vs 4pcs=0.12),
    # and Row 14 has a Tare mismatch (reference tare = 2.00 from Row 11, Row 14 has tare = 1.00).
    data = [
        RawInvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_qty_pcs=6,
            col_net=Decimal("10.0"),
            col_gross=Decimal("12.0"),
            col_cbm=Decimal("0.08"),
            row_num=11,
        ),
        RawInvoiceRow(
            col_po="PO1",
            col_item="ITEM2",
            col_qty_pcs=4,
            col_net=Decimal("10.0"),
            col_gross=Decimal("12.0"),
            col_cbm=Decimal("0.12"),
            row_num=13,
        ),
        RawInvoiceRow(
            col_po="PO1",
            col_item="ITEM3",
            col_qty_pcs=10,
            col_net=Decimal("10.0"),
            col_gross=Decimal("11.0"),
            col_cbm=Decimal("0.50"),
            row_num=14,
        ),
    ]
    column_mapping = {
        "col_po": "A",
        "col_item": "B",
        "col_qty_pcs": "C",
        "col_net": "D",
        "col_gross": "E",
        "col_cbm": "F",
    }
    monitor = PipelineMonitor(tmp_path / "monitor.json")

    with pytest.raises(DataValidationError) as exc_info:
        _process_table(
            current_table_data=data,
            table_id_str="Table 1",
            column_mapping=column_mapping,
            customer_decimals={},
            monitor=monitor,
            parser_mode="standard",
            ignore_tare_warning=False,
            ignore_cbm_warning=False,
        )

    err = exc_info.value
    assert err.bypassable_kinds == frozenset({"tare", "cbm"})
    assert len(err.errors) == 2
    assert "Row 14: Tare mismatch" in err.errors[0]
    assert "CBM Errors:" in err.errors[1]
    assert "Row 11 & 13: Qty/CBM wrong" in err.errors[1]

    rows = _process_table(
        current_table_data=data,
        table_id_str="Table 1",
        column_mapping=column_mapping,
        customer_decimals={},
        monitor=monitor,
        parser_mode="standard",
        ignore_tare_warning=True,
        ignore_cbm_warning=True,
    )
    assert len(rows) == 3


def test_process_table_fails_fast_on_hard_weight_error(tmp_path):
    from core.data_parser.pipeline import _process_table
    from core.utils.pipeline_monitor import PipelineMonitor

    data = [
        RawInvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_qty_pcs=6,
            col_net=Decimal("10.0"),
            col_gross=Decimal("9.0"),
            col_cbm=Decimal("0.08"),
            row_num=6,
        ),
        RawInvoiceRow(
            col_po="PO1",
            col_item="ITEM2",
            col_qty_pcs=4,
            col_net=Decimal("10.0"),
            col_gross=Decimal("12.0"),
            col_cbm=Decimal("0.12"),
            row_num=7,
        ),
    ]
    column_mapping = {
        "col_po": "A",
        "col_item": "B",
        "col_qty_pcs": "C",
        "col_net": "D",
        "col_gross": "E",
        "col_cbm": "F",
    }
    monitor = PipelineMonitor(tmp_path / "monitor.json")

    with pytest.raises(DataValidationError) as exc_info:
        _process_table(
            current_table_data=data,
            table_id_str="Table 1",
            column_mapping=column_mapping,
            customer_decimals={},
            monitor=monitor,
            parser_mode="standard",
            ignore_tare_warning=False,
            ignore_cbm_warning=False,
        )

    err = exc_info.value
    assert err.bypassable_kinds == frozenset()
    assert "Row 6: Gross <= Net" in str(err)
