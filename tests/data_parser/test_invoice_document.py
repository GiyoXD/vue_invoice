from decimal import Decimal
import pytest
from typing import Dict, Any

from core.models.invoice_row import InvoiceRow
from core.models.invoice_document import (
    InvoiceMetadata,
    InvoiceInfo,
    InvoiceDocument,
    Aggregations,
)


def test_invoice_info():
    info = InvoiceInfo(col_inv_no="INV-001", col_inv_date="2026-01-01", col_inv_ref="PO-999")
    assert info.col_inv_no == "INV-001"
    assert info.col_inv_date == "2026-01-01"
    assert info.col_inv_ref == "PO-999"

    d = info.model_dump(by_alias=True, exclude_none=True)
    assert d == {"col_inv_no": "INV-001", "col_inv_date": "2026-01-01", "col_inv_ref": "PO-999"}

    restored = InvoiceInfo.model_validate({"inv_no": "ABC", "inv_date": "2026-02-02", "inv_ref": "XYZ"})
    assert restored.col_inv_no == "ABC"
    assert restored.col_inv_date == "2026-02-02"
    assert restored.col_inv_ref == "XYZ"


def test_invoice_metadata(golden_invoice):
    meta = golden_invoice.metadata
    assert meta.filename == "CLW26038-1&2.xlsx"
    assert meta.client_prefix == "CLW26038"
    assert meta.worksheet_name == "Sheet1"
    assert meta.DAF_chunk_size == 2
    assert len(meta.warnings) > 0

    # Test to_dict
    d = meta.model_dump(by_alias=True, exclude_none=True)
    assert isinstance(d, dict)
    assert d["workbook_filename"] == "CLW26038-1&2.xlsx"
    assert d["filename"] == "CLW26038-1&2.xlsx"
    assert d["client_prefix"] == "CLW26038"
    assert d["worksheet_name"] == "Sheet1"
    assert d["DAF_chunk_size"] == 2

    # Test attribute and property access
    assert meta.worksheet_name == "Sheet1"
    assert meta.client_prefix == "CLW26038"

    # Test from_dict roundtrip
    restored = InvoiceMetadata.model_validate(d)
    assert restored.filename == meta.filename
    assert restored.client_prefix == meta.client_prefix
    assert restored.worksheet_name == meta.worksheet_name
    assert restored.DAF_chunk_size == meta.DAF_chunk_size
    assert restored.warnings == meta.warnings


def test_dot_access(golden_invoice):
    doc = golden_invoice

    assert doc.metadata is not None
    assert doc.metadata.filename == "CLW26038-1&2.xlsx"
    assert len(doc.detail_tables) == 2
    assert len(doc.detail_tables[0]) == 14
    assert len(doc.detail_tables[1]) == 26

    assert len(doc.detail_rows) == 40
    assert doc.detail_rows[0] is doc.detail_tables[0][0]
    assert doc.detail_rows[13] is doc.detail_tables[0][13]
    assert doc.detail_rows[14] is doc.detail_tables[1][0]


def test_aggregations_views(golden_invoice):
    st = golden_invoice.aggregations
    assert len(st.standard) > 0
    assert len(st.custom) > 0
    assert len(st.manifest_by_pallet_per_po) > 0
    assert len(st.daf) > 0
    assert len(st.item_merged) > 0


def test_footers_access(golden_invoice):
    doc = golden_invoice

    footers = doc.footer_data.model_dump()
    assert isinstance(footers, dict)
    assert "table_totals" in footers
    assert "grand_total" in footers
    assert "leather_summary" in footers

    # 2 tables
    assert len(footers["table_totals"]) == 2
    assert footers["table_totals"][0]["col_qty_pcs"] == 2379
    assert footers["table_totals"][1]["col_qty_pcs"] == 6034

    # Grand total PCS = 8413, pallets = 35
    assert footers["grand_total"]["col_qty_pcs"] == 8413
    assert footers["grand_total"]["col_pallet_count"] == 35
    assert Decimal(str(footers["grand_total"]["col_amount"])) == Decimal("293542.08")

    # Leather summary
    leather = footers["leather_summary"]
    assert isinstance(leather, list)
    buffalo = next(r for r in leather if r.get("leather_type") == "BUFFALO")
    cow = next(r for r in leather if r.get("leather_type") == "COW")
    assert buffalo["col_qty_pcs"] == 7992
    assert buffalo["col_pallet_count"] == 32
    assert cow["col_qty_pcs"] == 421
    assert cow["col_pallet_count"] == 3


def test_to_dict_export(golden_invoice):
    doc = golden_invoice
    d = doc.model_dump(by_alias=True, exclude_none=True)
    assert isinstance(d, dict)

    assert "metadata" in d
    assert "invoice_info" in d
    assert d["invoice_info"]["col_inv_no"] == "CLW26038-1&2"
    assert "price_adjustment" in d
    assert "detail_tables" in d
    assert "footer_data" in d
    assert "aggregations" in d
    assert "customer_decimals" in d

    assert d["metadata"]["workbook_filename"] == "CLW26038-1&2.xlsx"
    assert d["metadata"]["worksheet_name"] == "Sheet1"
    assert d["metadata"]["client_prefix"] == "CLW26038"

    assert isinstance(d["detail_tables"], list)
    assert len(d["detail_tables"]) == 2
    assert d["detail_tables"][0][0]["col_po"] == "PT2FL94"
    assert d["detail_tables"][0][0]["col_item"] == "140528"

    assert "standard" in d["aggregations"]
    assert "custom" in d["aggregations"]
    assert "manifest_by_pallet_per_po" in d["aggregations"]
    assert "daf" in d["aggregations"]
    assert "item_merged" in d["aggregations"]

    assert "table_totals" in d["footer_data"]
    assert "grand_total" in d["footer_data"]
    assert "leather_summary" in d["footer_data"]


def test_from_payload_roundtrip(golden_invoice):
    doc = golden_invoice
    payload = doc.model_dump(by_alias=True, exclude_none=True)

    restored = InvoiceDocument.model_validate(payload)

    assert restored.metadata.filename == doc.metadata.filename
    assert restored.metadata.worksheet_name == doc.metadata.worksheet_name
    assert restored.metadata.client_prefix == doc.metadata.client_prefix
    assert restored.metadata.DAF_chunk_size == doc.metadata.DAF_chunk_size
    assert restored.invoice_info.col_inv_no == "CLW26038-1&2"

    assert len(restored.detail_tables) == len(doc.detail_tables)
    assert len(restored.detail_rows) == len(doc.detail_rows)
    for restored_row in restored.detail_rows:
        assert isinstance(restored_row, InvoiceRow)

    assert restored.detail_rows[0].col_po == "PT2FL94"
    assert restored.detail_rows[0].col_item == "140528"
    assert restored.detail_rows[0].col_amount == Decimal("7711.25")

    assert restored.footer_data.model_dump() == payload["footer_data"]
    assert restored.aggregations.model_dump() == payload["aggregations"]
    assert restored.invoice_info.col_inv_no == payload["invoice_info"]["col_inv_no"]

    second_payload = restored.model_dump(by_alias=True, exclude_none=True)
    assert second_payload == payload


def test_customer_decimals_preservation_and_mapping(golden_invoice):
    custom_decimals = {"col_amount": 4, "col_net": 3}

    doc = golden_invoice.model_copy(update={"customer_decimals": custom_decimals})

    assert doc.customer_decimals == custom_decimals

    payload = doc.model_dump(by_alias=True, exclude_none=True)
    assert payload["customer_decimals"] == custom_decimals

    restored = InvoiceDocument.model_validate(payload)
    assert restored.customer_decimals == custom_decimals
