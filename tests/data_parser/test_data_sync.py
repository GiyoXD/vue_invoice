"""
Data synchronization observation tests.

Feeds fixed datasets through the real parser export path (export_invoice_data)
and checks that multi_table rows, every single_table view, table_totals,
grand_total and leather_summary agree EXACTLY (no tolerance).

These tests only observe. A failure is a finding about the current pipeline,
not a regression to patch inside this module.
"""
import copy
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pytest

from core.data_parser.data_processor.aggregations.schema import (
    DAF_SUM_COLUMNS,
    INVOICE_FOOTER_COLUMNS,
    LEATHER_SUMMARY_COLUMNS,
)
from core.data_parser.util.exporter import export_invoice_data
from core.models import InvoiceDocument
from core.services import AdjustmentService
from core.utils.normalization import quantize_decimal

DECIMALS: Dict[str, int] = {"col_amount": 2, "col_qty_sf": 2, "col_unit_price": 2}
FULL_VIEWS: Tuple[str, ...] = ("standard", "custom", "manifest_by_pallet_per_po", "item_merged")
ALL_VIEWS: Tuple[str, ...] = FULL_VIEWS + ("daf",)
ADJUSTMENT: List[List[Any]] = [["Rebate", -100.0]]


@pytest.fixture
def doc(tmp_path: Path, golden_invoice: InvoiceDocument) -> InvoiceDocument:
    tables = copy.deepcopy(golden_invoice.detail_tables)
    client_prefix = golden_invoice.metadata.client_prefix or "SYNC"
    decimals = dict(golden_invoice.customer_decimals or DECIMALS)

    _, document = export_invoice_data(
        output_dir=tmp_path,
        input_filename="SYNC_TEST.xlsx",
        input_stem="SYNC_TEST",
        actual_sheet_name="Invoice",
        aggregation_mode_used="standard",
        processed_tables=tables,
        warnings=[],
        customer_decimals=decimals,
        client_prefix=client_prefix,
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
            if col == "col_amount":
                continue
            assert sum(getattr(r, col) for r in rows) == getattr(totals, col), f"table_{i}.{col}"


def test_grand_total_matches_raw_rows(doc: InvoiceDocument) -> None:
    gt = doc.footer_data.grand_total
    for col in INVOICE_FOOTER_COLUMNS:
        if col == "col_amount":
            continue
        assert sum(getattr(r, col) for r in doc.detail_rows) == getattr(gt, col), col
    for r in doc.aggregations.standard:
        assert (
            quantize_decimal(r.col_qty_sf * r.col_unit_price, DECIMALS["col_amount"])
            == r.col_amount
        )
    assert sum(r.col_amount for r in doc.aggregations.standard) == gt.col_amount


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
        assert sum(getattr(r, col) for r in rows) == getattr(gt, col), f"{view}.{col}"


def test_daf_matches_grand_total(doc: InvoiceDocument) -> None:
    rows = doc.aggregations.daf
    assert rows, "daf view is empty"
    gt = doc.footer_data.grand_total
    for col in DAF_SUM_COLUMNS:
        assert sum(getattr(r, col) for r in rows) == getattr(gt, col), col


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
    assert sum(r.col_amount for r in rows) == adjusted_doc.footer_data.grand_total.col_amount


def test_adjusted_table_totals_match_grand_total(adjusted_doc: InvoiceDocument) -> None:
    assert (
        sum(t.col_amount for t in adjusted_doc.footer_data.table_totals)
        == adjusted_doc.footer_data.grand_total.col_amount
    )


def test_detail_tables_remain_unaltered_after_adjustment(doc: InvoiceDocument, adjusted_doc: InvoiceDocument) -> None:
    """detail_tables is immutable source of truth; price adjustment must never alter detail data."""
    assert doc.detail_tables == adjusted_doc.detail_tables
