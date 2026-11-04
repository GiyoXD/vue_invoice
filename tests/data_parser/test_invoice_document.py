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
from core.data_parser.data_processor import (
    build_aggregations,
    calculate_all_footers,
)


@pytest.fixture
def sample_rows():
    row1 = InvoiceRow(
        col_po="PO-100",
        col_item="ITM-A",
        col_desc="BUFFALO LEATHER UPPER",
        col_qty_pcs=50,
        col_pallet_count=1,
        col_qty_sf=Decimal("500.00"),
        col_net=Decimal("200.00"),
        col_gross=Decimal("220.00"),
        col_cbm=Decimal("1.50"),
        col_unit_price=Decimal("4.00"),
        col_amount=Decimal("2000.00"),
    )
    row2 = InvoiceRow(
        col_po="PO-100",
        col_item="ITM-B",
        col_desc="COW LEATHER LINING",
        col_qty_pcs=30,
        col_pallet_count=1,
        col_qty_sf=Decimal("300.00"),
        col_net=Decimal("150.00"),
        col_gross=Decimal("165.00"),
        col_cbm=Decimal("1.00"),
        col_unit_price=Decimal("3.50"),
        col_amount=Decimal("1050.00"),
    )
    row3 = InvoiceRow(
        col_po="PO-200",
        col_item="ITM-A",
        col_desc="BUFFALO LEATHER UPPER",
        col_qty_pcs=20,
        col_pallet_count=2,
        col_qty_sf=Decimal("200.00"),
        col_net=Decimal("80.00"),
        col_gross=Decimal("90.00"),
        col_cbm=Decimal("0.80"),
        col_unit_price=Decimal("4.00"),
        col_amount=Decimal("800.00"),
    )
    return row1, row2, row3


@pytest.fixture
def sample_metadata():
    return InvoiceMetadata(
        filename="test_invoice.xlsx",
        client_prefix="GIYO",
        worksheet_name="Packing List",
        DAF_compounding_input_mode="custom",
        DAF_chunk_size=10,
        DAF_intra_separator=" ",
        DAF_inter_separator="; ",
        timestamp="2026-10-17T12:00:00",
        warnings=["Sample warning"],
    )


@pytest.fixture
def sample_doc(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    detail_rows = [row1, row2, row3]
    single = build_aggregations(detail_rows)
    footers = calculate_all_footers(tables)
    info = InvoiceInfo(col_inv_no="INV-100", col_inv_date="2026-10-17", col_inv_ref="REF-99")
    return InvoiceDocument(
        metadata=sample_metadata,
        detail_tables=tables,
        aggregations=single,
        footer_data=footers,
        invoice_info=info,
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


def test_invoice_metadata(sample_metadata):
    meta = sample_metadata
    assert meta.filename == "test_invoice.xlsx"
    assert meta.client_prefix == "GIYO"
    assert meta.worksheet_name == "Packing List"
    assert meta.DAF_compounding_input_mode == "custom"
    assert meta.DAF_chunk_size == 10
    assert meta.warnings == ["Sample warning"]

    # Test to_dict
    d = meta.model_dump(by_alias=True, exclude_none=True)
    assert isinstance(d, dict)
    assert d["workbook_filename"] == "test_invoice.xlsx"
    assert d["filename"] == "test_invoice.xlsx"
    assert d["client_prefix"] == "GIYO"
    assert d["worksheet_name"] == "Packing List"
    assert d["DAF_chunk_size"] == 10

    # Test attribute and property access
    assert meta.worksheet_name == "Packing List"
    assert meta.client_prefix == "GIYO"

    # Test from_dict roundtrip
    restored = InvoiceMetadata.model_validate(d)
    assert restored.filename == meta.filename
    assert restored.client_prefix == meta.client_prefix
    assert restored.worksheet_name == meta.worksheet_name
    assert restored.DAF_chunk_size == meta.DAF_chunk_size
    assert restored.warnings == meta.warnings


def test_dot_access(sample_doc, sample_rows, sample_metadata):
    row1, row2, row3 = sample_rows
    doc = sample_doc

    assert doc.metadata is sample_metadata
    assert doc.metadata.filename == "test_invoice.xlsx"
    assert len(doc.detail_tables) == 2
    assert doc.detail_tables[0][0] is row1
    assert doc.detail_tables[0][1] is row2
    assert doc.detail_tables[1][0] is row3

    assert len(doc.detail_rows) == 3
    assert doc.detail_rows[0] is row1
    assert doc.detail_rows[1] is row2
    assert doc.detail_rows[2] is row3


def test_aggregations_views(sample_doc):
    st = sample_doc.aggregations
    assert len(st.standard) > 0
    assert len(st.custom) > 0
    assert len(st.manifest_by_pallet_per_po) > 0
    assert len(st.daf) > 0
    assert len(st.item_merged) > 0


def test_footers_access(sample_doc):
    doc = sample_doc

    footers = doc.footer_data.model_dump()
    assert isinstance(footers, dict)
    assert "table_totals" in footers
    assert "grand_total" in footers
    assert "leather_summary" in footers

    # 2 tables
    assert len(footers["table_totals"]) == 2

    # Grand total PCS = 50 + 30 + 20 = 100
    assert footers["grand_total"]["col_qty_pcs"] == 100

    # Leather summary
    leather = footers["leather_summary"]
    assert isinstance(leather, list)
    buffalo = next(r for r in leather if r.get("leather_type") == "BUFFALO")
    cow = next(r for r in leather if r.get("leather_type") == "COW")
    assert buffalo["col_qty_pcs"] == 70
    assert cow["col_qty_pcs"] == 30


def test_to_dict_export(sample_doc):
    doc = sample_doc
    d = doc.model_dump(by_alias=True, exclude_none=True)
    assert isinstance(d, dict)

    assert "metadata" in d
    assert "invoice_info" in d
    assert d["invoice_info"]["col_inv_no"] == "INV-100"
    assert "price_adjustment" in d
    assert "detail_tables" in d
    assert "footer_data" in d
    assert "aggregations" in d
    assert "customer_decimals" in d

    assert d["metadata"]["workbook_filename"] == "test_invoice.xlsx"
    assert d["metadata"]["worksheet_name"] == "Packing List"
    assert d["metadata"]["client_prefix"] == "GIYO"

    assert isinstance(d["detail_tables"], list)
    assert len(d["detail_tables"]) == 2
    assert d["detail_tables"][0][0]["col_po"] == "PO-100"
    assert d["detail_tables"][0][0]["col_item"] == "ITM-A"

    assert "standard" in d["aggregations"]
    assert "custom" in d["aggregations"]
    assert "manifest_by_pallet_per_po" in d["aggregations"]

    assert "table_totals" in d["footer_data"]
    assert "grand_total" in d["footer_data"]
    assert "leather_summary" in d["footer_data"]


def test_from_payload_roundtrip(sample_doc):
    doc = sample_doc
    payload = doc.model_dump(by_alias=True, exclude_none=True)

    restored = InvoiceDocument.model_validate(payload)

    assert restored.metadata.filename == doc.metadata.filename
    assert restored.metadata.worksheet_name == doc.metadata.worksheet_name
    assert restored.metadata.client_prefix == doc.metadata.client_prefix
    assert restored.metadata.DAF_chunk_size == doc.metadata.DAF_chunk_size
    assert restored.invoice_info.col_inv_no == "INV-100"

    assert len(restored.detail_tables) == len(doc.detail_tables)
    assert len(restored.detail_rows) == len(doc.detail_rows)
    for restored_row in restored.detail_rows:
        assert isinstance(restored_row, InvoiceRow)

    assert restored.detail_rows[0].col_po == "PO-100"
    assert restored.detail_rows[0].col_item == "ITM-A"
    assert restored.detail_rows[0].col_amount == Decimal("2000.00")

    assert restored.footer_data.model_dump() == payload["footer_data"]
    assert restored.aggregations.model_dump() == payload["aggregations"]
    assert restored.invoice_info.col_inv_no == payload["invoice_info"]["col_inv_no"]

    second_payload = restored.model_dump(by_alias=True, exclude_none=True)
    assert second_payload == payload


def test_customer_decimals_preservation_and_mapping(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    custom_decimals = {"col_amount": 4, "col_net": 3}

    doc = InvoiceDocument(
        metadata=sample_metadata,
        detail_tables=tables,
        customer_decimals=custom_decimals,
    )

    assert doc.customer_decimals == custom_decimals

    payload = doc.model_dump(by_alias=True, exclude_none=True)
    assert payload["customer_decimals"] == custom_decimals

    restored = InvoiceDocument.model_validate(payload)
    assert restored.customer_decimals == custom_decimals

