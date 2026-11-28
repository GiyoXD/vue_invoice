from decimal import Decimal

from core.data_parser import data_processor


from core.data_parser.raw_row import RawInvoiceRow


def test_cbm_column():
    extract_rows = [
        RawInvoiceRow(
            col_po="A1",
            col_item="I1",
            col_qty_sf=Decimal("100.5"),
            col_cbm_raw="1x2x3",
            col_unit_price=Decimal("1.5"),
            col_amount=Decimal("150.75"),
        )
    ]
    processed = data_processor.process_cbm_column(extract_rows)
    assert processed[0].col_cbm == Decimal("6.0000")
