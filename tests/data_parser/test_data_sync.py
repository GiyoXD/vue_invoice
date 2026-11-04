"""
Data synchronization observation tests.

Feeds fixed datasets through the real parser export path (export_invoice_data)
and checks that multi_table rows, every single_table view, table_totals,
grand_total and leather_summary agree EXACTLY (no tolerance).

These tests only observe. A failure is a finding about the current pipeline,
not a regression to patch inside this module.
"""
import copy
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pytest

from core.data_parser.data_processor.aggregations.schema import (
    DAF_SUM_COLUMNS,
    INVOICE_FOOTER_COLUMNS,
    LEATHER_SUMMARY_COLUMNS,
)
from core.data_parser.util.exporter import export_invoice_data
from core.models import InvoiceDocument, InvoiceRow
from core.services import AdjustmentService

DECIMALS: Dict[str, int] = {"col_amount": 2, "col_qty_sf": 2, "col_unit_price": 2}
FULL_VIEWS: Tuple[str, ...] = ("standard", "custom", "manifest_by_pallet_per_po", "item_merged")
ALL_VIEWS: Tuple[str, ...] = FULL_VIEWS + ("daf",)
ADJUSTMENT: List[List[Any]] = [["Rebate", -100.0]]


def _row(
    po: str,
    item: str,
    desc: str,
    pallet: int,
    pcs: int,
    sf: Decimal,
    price: Decimal,
    amount: Decimal,
    net: Decimal,
    gross: Decimal,
    cbm: Decimal,
) -> InvoiceRow:
    return InvoiceRow(
        col_po=po,
        col_item=item,
        col_desc=desc,
        col_pallet_count=pallet,
        col_qty_pcs=pcs,
        col_qty_sf=sf,
        col_unit_price=price,
        col_amount=amount,
        col_net=net,
        col_gross=gross,
        col_cbm=cbm,
    )


# Control case: 2dp everywhere, amount == sf * price exactly. Expected fully synced.
CLEAN_TABLES: List[List[InvoiceRow]] = [
    [
        _row("PO-001", "ITEM-A", "BUFFALO LEATHER", 1, 10, Decimal("100.00"), Decimal("2.50"), Decimal("250.00"), Decimal("50.00"), Decimal("55.00"), Decimal("1.20")),
        _row("PO-001", "ITEM-B", "COW LEATHER",     1, 20, Decimal("200.00"), Decimal("1.50"), Decimal("300.00"), Decimal("80.00"), Decimal("88.00"), Decimal("2.40")),
        _row("PO-002", "ITEM-C", "COW LEATHER",     2, 30, Decimal("150.00"), Decimal("3.00"), Decimal("450.00"), Decimal("60.00"), Decimal("66.00"), Decimal("1.80")),
    ],
    [
        _row("PO-001", "ITEM-A", "BUFFALO LEATHER", 1,  5, Decimal("50.00"),  Decimal("2.50"), Decimal("125.00"), Decimal("25.00"), Decimal("27.50"), Decimal("0.60")),
        _row("PO-003", "ITEM-D", "COW LEATHER",     1, 15, Decimal("80.00"),  Decimal("2.00"), Decimal("160.00"), Decimal("40.00"), Decimal("44.00"), Decimal("0.90")),
    ],
]

# Mirrors real parser output: 3dp sf, 4dp distributed net/gross, half-cent values,
# one amount that is not exactly sf * price. Designed to expose rounding drift.
REALISTIC_TABLES: List[List[InvoiceRow]] = [
    [
        _row("PO-101", "ITEM-X", "BUFFALO LEATHER", 1, 7, Decimal("33.335"), Decimal("1.15"), Decimal("38.34"),  Decimal("10.3335"), Decimal("11.6665"), Decimal("0.335")),
        _row("PO-101", "ITEM-Y", "COW LEATHER",     1, 7, Decimal("33.335"), Decimal("1.15"), Decimal("38.34"),  Decimal("10.3335"), Decimal("11.6665"), Decimal("0.335")),
        _row("PO-102", "ITEM-Z", "COW LEATHER",     1, 7, Decimal("33.335"), Decimal("1.15"), Decimal("38.34"),  Decimal("10.3330"), Decimal("11.6670"), Decimal("0.330")),
    ],
    [
        _row("PO-101", "ITEM-X", "BUFFALO LEATHER", 1, 3, Decimal("12.345"), Decimal("2.35"), Decimal("29.01"),  Decimal("4.4445"),  Decimal("5.5555"),  Decimal("0.145")),
        _row("PO-103", "ITEM-W", "COW LEATHER",     1, 9, Decimal("45.680"), Decimal("2.35"), Decimal("107.30"), Decimal("15.5555"), Decimal("17.4445"), Decimal("0.455")),
    ],
]

DATASETS: Dict[str, List[List[InvoiceRow]]] = {
    "clean": CLEAN_TABLES,
    "realistic": REALISTIC_TABLES,
}


@pytest.fixture(params=sorted(DATASETS))
def doc(request: pytest.FixtureRequest, tmp_path: Path) -> InvoiceDocument:
    tables = copy.deepcopy(DATASETS[request.param])
    _, document = export_invoice_data(
        output_dir=tmp_path,
        input_filename="SYNC_TEST.xlsx",
        input_stem="SYNC_TEST",
        actual_sheet_name="Invoice",
        aggregation_mode_used="standard",
        processed_tables=tables,
        warnings=[],
        customer_decimals=dict(DECIMALS),
        client_prefix="SYNC",
        return_document=True,
    )
    assert document.footer_data.grand_total.col_amount > 0
    return document


@pytest.fixture
def adjusted_doc(doc: InvoiceDocument) -> InvoiceDocument:
    cloned = copy.deepcopy(doc)
    AdjustmentService.apply_price_adjustments(cloned, ADJUSTMENT)
    return cloned


# --- 1. footer vs detail_tables rows ---------------------------------------

def test_table_totals_match_raw_rows(doc: InvoiceDocument) -> None:
    table_totals = doc.footer_data.table_totals
    assert len(table_totals) == len(doc.detail_tables)
    for i, (rows, totals) in enumerate(zip(doc.detail_tables, table_totals)):
        for col in INVOICE_FOOTER_COLUMNS:
            assert sum(r[col] for r in rows) == getattr(totals, col), f"table_{i}.{col}"


def test_grand_total_matches_raw_rows(doc: InvoiceDocument) -> None:
    gt = doc.footer_data.grand_total
    for col in INVOICE_FOOTER_COLUMNS:
        assert sum(r[col] for r in doc.detail_rows) == getattr(gt, col), col


def test_grand_total_matches_table_totals(doc: InvoiceDocument) -> None:
    gt = doc.footer_data.grand_total
    for col in INVOICE_FOOTER_COLUMNS:
        assert sum(getattr(t, col) for t in doc.footer_data.table_totals) == getattr(gt, col), col


# --- 2. aggregations views vs grand_total ----------------------------------

@pytest.mark.parametrize("view", FULL_VIEWS)
def test_single_table_view_matches_grand_total(doc: InvoiceDocument, view: str) -> None:
    rows = getattr(doc.aggregations, view)
    assert rows, f"{view} view is empty"
    gt = doc.footer_data.grand_total
    for col in INVOICE_FOOTER_COLUMNS:
        assert sum(r[col] for r in rows) == getattr(gt, col), f"{view}.{col}"


def test_daf_matches_grand_total(doc: InvoiceDocument) -> None:
    rows = doc.aggregations.daf
    assert rows, "daf view is empty"
    gt = doc.footer_data.grand_total
    for col in DAF_SUM_COLUMNS:
        assert sum(r[col] for r in rows) == getattr(gt, col), col


# --- 3. leather_summary vs grand_total --------------------------------------

def test_leather_summary_matches_grand_total(doc: InvoiceDocument) -> None:
    records = doc.footer_data.leather_summary
    assert records, "leather_summary is empty"
    gt = doc.footer_data.grand_total
    for col in LEATHER_SUMMARY_COLUMNS:
        assert sum(r[col] for r in records) == getattr(gt, col), col


# --- 4. after price adjustment ---------------------------------------------

@pytest.mark.parametrize("view", ALL_VIEWS)
def test_adjusted_view_amount_matches_grand_total(adjusted_doc: InvoiceDocument, view: str) -> None:
    rows = getattr(adjusted_doc.aggregations, view)
    assert rows, f"{view} view is empty"
    assert sum(r["col_amount"] for r in rows) == adjusted_doc.footer_data.grand_total.col_amount


def test_adjusted_table_totals_match_grand_total(adjusted_doc: InvoiceDocument) -> None:
    assert (
        sum(t.col_amount for t in adjusted_doc.footer_data.table_totals)
        == adjusted_doc.footer_data.grand_total.col_amount
    )


def test_detail_tables_remain_unaltered_after_adjustment(doc: InvoiceDocument, adjusted_doc: InvoiceDocument) -> None:
    """detail_tables is immutable source of truth; price adjustment must never alter detail data."""
    assert doc.detail_tables == adjusted_doc.detail_tables
