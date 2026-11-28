from decimal import Decimal
import pytest

from core.data_parser import data_processor
from core.data_parser.raw_row import RawInvoiceRow


def test_distribute_values():
    rows = [
        RawInvoiceRow(col_po="A1", col_item="I1", col_qty_sf=Decimal("50"), col_amount=Decimal("100")),
        RawInvoiceRow(col_po="A1", col_item="I2", col_qty_sf=Decimal("30"), col_amount=None),
        RawInvoiceRow(col_po="A1", col_item="I3", col_qty_sf=Decimal("20"), col_amount=None),
    ]
    processed = data_processor.distribute_values(
        rows,
        columns_to_distribute=["col_amount"],
        basis_column="col_qty_sf",
    )
    assert processed[0].col_amount == Decimal("50.0000")
    assert processed[1].col_amount == Decimal("30.0000")
    assert processed[2].col_amount == Decimal("20.0000")


def test_distribute_values_parent_without_basis():
    # Row 0 has value to distribute (100) but NO basis (None). Rows 1 and 2 have basis.
    # Ensure row 0 is zeroed out and sum is not duplicated.
    data = [
        RawInvoiceRow(col_po="A1", col_item="I1", col_qty_sf=None, col_amount=Decimal("100")),
        RawInvoiceRow(col_po="A1", col_item="I2", col_qty_sf=Decimal("60"), col_amount=None),
        RawInvoiceRow(col_po="A1", col_item="I3", col_qty_sf=Decimal("40"), col_amount=None),
    ]
    processed = data_processor.distribute_values(
        data,
        columns_to_distribute=["col_amount"],
        basis_column="col_qty_sf",
    )
    assert processed[0].col_amount == Decimal("0.0000")
    assert processed[1].col_amount == Decimal("60.0000")
    assert processed[2].col_amount == Decimal("40.0000")


@pytest.mark.parametrize(
    ("total", "n"),
    [("0.05", 9), ("0.06", 11), ("0.01", 5), ("1.00", 3), ("10.00", 7)],
)
def test_distribute_values_never_negative_and_conserves_sum(total: str, n: int):
    rows = [
        RawInvoiceRow(
            col_po="P1",
            col_item=f"I{i}",
            col_qty_pcs=1,
            col_net=Decimal(total) if i == 0 else None,
        )
        for i in range(n)
    ]
    processed = data_processor.distribute_values(
        rows,
        columns_to_distribute=["col_net"],
        basis_column="col_qty_pcs",
        decimals_map={"col_net": 2},
    )
    vals = [r.col_net for r in processed]
    assert all(v is not None and v >= 0 for v in vals)
    assert sum(vals, Decimal(0)) == Decimal(total)


def test_distribute_values_col_cbm_without_raw_string():
    rows = [
        RawInvoiceRow(
            col_po="P1",
            col_item=f"I{i}",
            col_qty_pcs=1,
            col_cbm=Decimal("0.05") if i == 0 else None,
            col_cbm_raw=None,
        )
        for i in range(9)
    ]
    processed = data_processor.distribute_values(
        rows,
        columns_to_distribute=["col_cbm"],
        basis_column="col_qty_pcs",
        decimals_map={"col_cbm": 2},
    )
    assert processed[0].col_cbm_raw == "0.05"
    vals = [r.col_cbm for r in processed]
    assert all(v is not None and v >= 0 for v in vals)
    assert sum(vals, Decimal(0)) == Decimal("0.05")
