from collections.abc import Mapping
from decimal import Decimal
from pathlib import Path
import pytest
from typing import Dict, Any

from core.models.invoice_row import InvoiceRow
from core.models.invoice_document import InvoiceMetadata, InvoiceDocument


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


def test_invoice_metadata(sample_metadata):
    meta = sample_metadata
    assert meta.filename == "test_invoice.xlsx"
    assert meta.client_prefix == "GIYO"
    assert meta.worksheet_name == "Packing List"
    assert meta.DAF_compounding_input_mode == "custom"
    assert meta.DAF_chunk_size == 10
    assert meta.warnings == ["Sample warning"]

    # Test to_dict
    d = meta.to_dict()
    assert isinstance(d, dict)
    assert d["workbook_filename"] == "test_invoice.xlsx"
    assert d["filename"] == "test_invoice.xlsx"
    assert d["client_prefix"] == "GIYO"
    assert d["worksheet_name"] == "Packing List"
    assert d["DAF_chunk_size"] == 10

    # Test dict-like access
    assert meta["workbook_filename"] == "test_invoice.xlsx"
    assert meta["worksheet_name"] == "Packing List"
    assert meta.get("client_prefix") == "GIYO"
    assert meta.get("unknown_key", "default") == "default"

    # F-08: Ensure methods like 'to_dict' or 'from_dict' are not leaked as dict keys
    with pytest.raises(KeyError):
        _ = meta["to_dict"]
    with pytest.raises(KeyError):
        _ = meta["from_dict"]
    assert "to_dict" not in meta

    # Test from_dict roundtrip
    restored = InvoiceMetadata.from_dict(d)
    assert restored.filename == meta.filename
    assert restored.client_prefix == meta.client_prefix
    assert restored.worksheet_name == meta.worksheet_name
    assert restored.DAF_chunk_size == meta.DAF_chunk_size
    assert restored.warnings == meta.warnings


def test_create_invoice_document_with_invoice_rows(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    assert isinstance(doc, InvoiceDocument)
    assert isinstance(doc, Mapping)
    assert len(doc.tables) == 2


def test_dot_access(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    # doc.metadata
    assert doc.metadata is sample_metadata
    assert doc.metadata.filename == "test_invoice.xlsx"
    assert doc.metadata.client_prefix == "GIYO"

    # doc.tables
    assert doc.tables == tables
    assert len(doc.tables) == 2
    assert doc.tables[0][0] is row1
    assert doc.tables[0][1] is row2
    assert doc.tables[1][0] is row3

    # doc.base_rows (flattened rows)
    assert len(doc.base_rows) == 3
    assert doc.base_rows[0] is row1
    assert doc.base_rows[1] is row2
    assert doc.base_rows[2] is row3


def test_lazy_computation_get_single_table(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    # Standard mode
    std = doc.get_single_table("standard")
    assert isinstance(std, list)
    assert len(std) > 0

    # Custom mode
    cust = doc.get_single_table("custom")
    assert isinstance(cust, list)
    assert len(cust) > 0

    # Item merged mode
    item_merged = doc.get_single_table("item_merged")
    assert isinstance(item_merged, list)

    # DAF mode
    daf = doc.get_single_table("daf")
    assert isinstance(daf, list)

    # Per PO mode
    per_po = doc.get_single_table("per_po")
    assert isinstance(per_po, list)
    assert len(per_po) > 0

    # Manifest by pallet alias
    per_po_alias = doc.get_single_table("manifest_by_pallet_per_po")
    assert per_po_alias == per_po

    # Test cached reuse
    assert doc.get_single_table("standard") is std

    # Invalid mode
    with pytest.raises(ValueError, match="Unsupported single table mode"):
        doc.get_single_table("invalid_mode_xyz")


def test_lazy_computation_footers(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    footers = doc.footers
    assert isinstance(footers, dict)
    assert "table_footer_data" in footers
    assert "grand_total_footer" in footers
    assert "leather_summary" in footers

    # 2 tables
    assert len(footers["table_footer_data"]) == 2

    # Grand total PCS = 50 + 30 + 20 = 100
    assert footers["grand_total_footer"]["col_qty_pcs"] == 100

    # Leather summary
    leather = footers["leather_summary"]
    assert "BUFFALO" in leather
    assert "COW" in leather
    assert leather["BUFFALO"]["col_qty_pcs"] == 70  # 50 + 20
    assert leather["COW"]["col_qty_pcs"] == 30      # 30


def test_dict_access(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    # doc["multi_table"]
    assert doc["multi_table"] == tables
    assert doc["tables"] == tables

    # doc.get("metadata")
    assert doc.get("metadata") is sample_metadata
    assert doc["metadata"] is sample_metadata

    # doc["single_table"]
    single_tbl = doc["single_table"]
    assert isinstance(single_tbl, dict)
    assert "standard" in single_tbl
    assert "custom" in single_tbl
    assert "item_merged" in single_tbl
    assert "daf" in single_tbl
    assert "manifest_by_pallet_per_po" in single_tbl

    # doc["footer_data"]
    footer_data = doc["footer_data"]
    assert isinstance(footer_data, dict)
    assert "table_totals" in footer_data
    assert "grand_total" in footer_data
    assert "leather_summary" in footer_data

    # doc["price_adjustment"]
    assert doc["price_adjustment"] == []

    # doc["customer_decimals"] (F-02)
    assert doc["customer_decimals"] == {}

    # Mapping protocol methods
    assert len(doc) >= 6
    assert "multi_table" in doc
    assert "tables" in doc
    assert "single_table" in doc
    assert "footer_data" in doc
    assert "metadata" in doc
    assert "price_adjustment" in doc
    assert "customer_decimals" in doc

    keys = list(iter(doc))
    for expected_key in ["metadata", "multi_table", "single_table", "footer_data", "price_adjustment", "customer_decimals"]:
        assert expected_key in keys

    assert doc.get("non_existing_key", "default_val") == "default_val"

    with pytest.raises(KeyError):
        _ = doc["non_existing_key_xyz"]


def test_to_dict_export(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    d = doc.to_dict()
    assert isinstance(d, dict)

    # Check top-level keys matching legacy exporter + customer_decimals
    assert "metadata" in d
    assert "price_adjustment" in d
    assert "multi_table" in d
    assert "footer_data" in d
    assert "single_table" in d
    assert "customer_decimals" in d

    # Metadata contents
    assert d["metadata"]["workbook_filename"] == "test_invoice.xlsx"
    assert d["metadata"]["worksheet_name"] == "Packing List"
    assert d["metadata"]["client_prefix"] == "GIYO"

    # Multi table contents: list of lists of serialized dicts
    assert isinstance(d["multi_table"], list)
    assert len(d["multi_table"]) == 2
    assert isinstance(d["multi_table"][0][0], dict)
    assert d["multi_table"][0][0]["col_po"] == "PO-100"
    assert d["multi_table"][0][0]["col_item"] == "ITM-A"

    # Single table contents
    assert "standard" in d["single_table"]
    assert "custom" in d["single_table"]
    assert "manifest_by_pallet_per_po" in d["single_table"]

    # Footer data contents
    assert "table_totals" in d["footer_data"]
    assert "grand_total" in d["footer_data"]
    assert "leather_summary" in d["footer_data"]


def test_from_payload_roundtrip(sample_metadata, sample_rows):
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    # Export to dict
    payload = doc.to_dict()

    # Reconstruct from payload
    restored = InvoiceDocument.from_payload(payload)

    # Verify metadata
    assert restored.metadata.filename == doc.metadata.filename
    assert restored.metadata.worksheet_name == doc.metadata.worksheet_name
    assert restored.metadata.client_prefix == doc.metadata.client_prefix
    assert restored.metadata.DAF_chunk_size == doc.metadata.DAF_chunk_size

    # Verify tables & rows
    assert len(restored.tables) == len(doc.tables)
    assert len(restored.base_rows) == len(doc.base_rows)
    for restored_row in restored.base_rows:
        assert isinstance(restored_row, InvoiceRow)

    assert restored.base_rows[0].col_po == "PO-100"
    assert restored.base_rows[0].col_item == "ITM-A"
    assert restored.base_rows[0].col_amount == Decimal("2000.00")

    # Verify precomputed footer and single_table mapping access
    assert restored["footer_data"] == payload["footer_data"]
    assert restored["single_table"] == payload["single_table"]

    # Verify second-pass export equals initial payload
    second_payload = restored.to_dict()
    assert second_payload == payload


def test_precomputed_data_bypass():
    metadata = InvoiceMetadata(filename="dummy.xlsx")
    fake_single_table = {
        "standard": [{"fake": "data"}],
        "custom": [],
        "manifest_by_pallet_per_po": [],
        "daf": [],
        "item_merged": [],
    }
    fake_footer_data = {
        "table_totals": [{"total": 123}],
        "grand_total": {"total": 123},
        "leather_summary": [],
    }

    doc = InvoiceDocument(
        metadata=metadata,
        tables=[],
        _precomputed_single_table=fake_single_table,
        _precomputed_footer_data=fake_footer_data,
    )

    # get_single_table should return the precomputed standard table directly
    assert doc.get_single_table("standard") == [{"fake": "data"}]

    # footers should contain precomputed values
    assert doc.footers["table_totals"] == [{"total": 123}]
    assert doc["footer_data"]["table_totals"] == [{"total": 123}]


# --- Adversarial Audit Tests ---

def test_equality_preserved_after_lazy_queries(sample_metadata, sample_rows):
    """F-01: Verifies doc1 == doc2 even after queries populate lazy caches on doc1."""
    row1, row2, row3 = sample_rows
    tables1 = [[row1, row2], [row3]]
    tables2 = [[row1, row2], [row3]]

    doc1 = InvoiceDocument(metadata=sample_metadata, tables=tables1)
    doc2 = InvoiceDocument(metadata=sample_metadata, tables=tables2)

    assert doc1 == doc2

    # Query lazy single table and footers on doc1
    _ = doc1.get_single_table("standard")
    _ = doc1.footers

    # Because compare=False is set on cached fields, doc1 == doc2 must still hold
    assert doc1 == doc2


def test_customer_decimals_preservation_and_mapping(sample_metadata, sample_rows):
    """F-02: Verifies customer_decimals survives to_dict() and mapping access."""
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    custom_decimals = {"col_amount": 4, "col_net": 3}

    doc = InvoiceDocument(
        metadata=sample_metadata,
        tables=tables,
        customer_decimals=custom_decimals,
    )

    # Dict and attribute access
    assert doc.customer_decimals == custom_decimals
    assert doc["customer_decimals"] == custom_decimals
    assert "customer_decimals" in doc
    assert doc.get("customer_decimals") == custom_decimals

    # Serialization and roundtrip
    payload = doc.to_dict()
    assert payload["customer_decimals"] == custom_decimals

    restored = InvoiceDocument.from_payload(payload)
    assert restored.customer_decimals == custom_decimals
    assert restored["customer_decimals"] == custom_decimals


def test_null_payload_robustness():
    """F-03: Verifies from_payload handles explicit None values without TypeError."""
    null_payload = {
        "metadata": {
            "filename": None,
            "client_prefix": None,
            "worksheet_name": None,
            "DAF_compounding_input_mode": None,
            "DAF_chunk_size": None,
            "DAF_intra_separator": None,
            "DAF_inter_separator": None,
            "timestamp": None,
            "warnings": None,
        },
        "multi_table": None,
        "tables": None,
        "price_adjustment": None,
        "customer_decimals": None,
        "single_table": None,
        "footer_data": None,
    }

    doc = InvoiceDocument.from_payload(null_payload)

    assert doc.metadata.filename == ""
    assert doc.metadata.client_prefix == ""
    assert doc.metadata.worksheet_name == ""
    assert doc.metadata.DAF_compounding_input_mode == "custom"
    assert doc.metadata.DAF_chunk_size == 15
    assert doc.metadata.DAF_intra_separator == " "
    assert doc.metadata.DAF_inter_separator == "; "
    assert doc.metadata.warnings == []
    assert doc.tables == []
    assert doc.price_adjustment == []
    assert doc.customer_decimals == {}
    assert doc.base_rows == []

    d = doc.to_dict()
    assert isinstance(d, dict)
    assert d["multi_table"] == []
    assert d["customer_decimals"] == {}


def test_mapping_invariants(sample_metadata, sample_rows):
    """F-04: Asserts len(doc) == len(list(iter(doc))) and all keys are accessible."""
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(
        metadata=sample_metadata,
        tables=tables,
        extra={"custom_attr": "extra_value"},
    )

    doc_len = len(doc)
    doc_keys = list(iter(doc))

    assert doc_len == len(doc_keys)
    assert all(k in doc for k in doc_keys)
    assert all(k in doc for k in doc.keys())

    # "tables" alias works for getitem and contains
    assert "tables" in doc
    assert doc["tables"] == doc["multi_table"]
    # "tables" alias should not create duplicate entries in keys()
    assert doc_keys.count("tables") == 0
    assert doc_keys.count("multi_table") == 1


def test_empty_document(sample_metadata):
    """Tests that empty document tables=[] works cleanly."""
    doc = InvoiceDocument(metadata=sample_metadata, tables=[])

    assert doc.base_rows == []
    assert doc.get_single_table("standard") == []
    assert doc.get_single_table("custom") == []
    assert doc.get_single_table("per_po") == []

    footers = doc.footers
    assert isinstance(footers, dict)
    assert footers["table_footer_data"] == []

    exported = doc.to_dict()
    assert isinstance(exported, dict)
    assert exported["multi_table"] == []


def test_partial_precomputed_fallback(sample_metadata, sample_rows):
    """F-05: Missing mode in precomputed table computes dynamically from base_rows."""
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]

    # Only supply "standard" precomputed table
    precomputed = {
        "standard": [{"col_item": "SPECIAL_PRECOMPUTED", "col_amount": 9999}],
    }

    doc = InvoiceDocument(
        metadata=sample_metadata,
        tables=tables,
        _precomputed_single_table=precomputed,
    )

    # Standard should return the precomputed list
    std = doc.get_single_table("standard")
    assert std == [{"col_item": "SPECIAL_PRECOMPUTED", "col_amount": 9999}]

    # Custom was NOT in precomputed; should fall back to dynamic computation from base_rows
    cust = doc.get_single_table("custom")
    assert isinstance(cust, list)
    assert len(cust) > 0
    # Confirm it came from actual base_rows
    items = [r.get("col_item") for r in cust]
    assert "ITM-A" in items

    # Per PO was NOT in precomputed; should also fall back to dynamic computation
    per_po = doc.get_single_table("per_po")
    assert isinstance(per_po, list)
    assert len(per_po) > 0


def test_parser_export_produces_invoice_document(tmp_path, sample_rows):
    """Step 2: export_invoice_data with return_document=True returns (output_json_path, doc)."""
    import json
    from core.data_parser.util.exporter import export_invoice_data

    row1, row2, row3 = sample_rows
    processed_tables = [[row1.to_dict(), row2.to_dict()], [row3.to_dict()]]

    result = export_invoice_data(
        output_dir=tmp_path,
        input_filename="test_file.xlsx",
        input_stem="test_file",
        actual_sheet_name="Sheet1",
        aggregation_mode_used="custom",
        processed_tables=processed_tables,
        warnings=["Test warning"],
        customer_decimals={"col_amount": 2},
        client_prefix="test",
        return_document=True,
    )

    assert isinstance(result, tuple)
    assert len(result) == 2
    output_path, doc = result

    assert isinstance(output_path, Path)
    assert output_path.exists()
    assert isinstance(doc, InvoiceDocument)
    assert doc.metadata.filename == "test_file.xlsx"
    assert doc.metadata.worksheet_name == "Sheet1"
    assert doc.metadata.client_prefix == "test"
    assert doc.customer_decimals == {"col_amount": 2}
    assert len(doc.tables) == 2

    with open(output_path, "r", encoding="utf-8") as f:
        file_json = json.load(f)

    # Document matches exported JSON
    assert file_json["metadata"]["workbook_filename"] == doc.metadata.filename
    assert file_json["customer_decimals"] == doc.customer_decimals
    # Footer data matches when serialized
    from core.data_parser.util.serializer import Serializer
    expected_footer = json.loads(Serializer.serialize_to_json(doc["footer_data"]))
    assert file_json["footer_data"] == expected_footer


def test_parse_result_tuple_compatibility():
    """Step 2: ParseResult unpacks as 2-tuple (path, stem) and has .document attribute."""
    from core.data_parser.main import ParseResult
    from core.data_parser import ParseResult as PackageParseResult

    assert PackageParseResult is ParseResult

    dummy_path = Path("/tmp/test.json")
    dummy_stem = "test"
    dummy_meta = InvoiceMetadata(filename="test.xlsx")
    dummy_doc = InvoiceDocument(metadata=dummy_meta, tables=[])

    res = ParseResult(dummy_path, dummy_stem, dummy_doc)

    # Verifies ParseResult unpacks as 2-tuple: path, stem = res
    path, stem = res
    assert path == dummy_path
    assert stem == dummy_stem
    assert len(res) == 2

    # Verifies attribute access and res.document
    assert res.output_json_path == dummy_path
    assert res.input_stem == dummy_stem
    assert res.document is dummy_doc


def test_orchestrator_and_generator_context_integration(tmp_path, sample_metadata, sample_rows):
    """Step 3: Test Orchestrator and GeneratorContext integration with InvoiceDocument."""
    import json
    from unittest.mock import patch
    from core.orchestrator import Orchestrator
    from core.data_parser.main import ParseResult
    from core.invoice_generator.generate_invoice import _initialize_context, GeneratorContext
    from core.invoice_generator.models.request import (
        InvoiceGenerationRequest,
        InvoicePathConfig,
        ExplicitOverrides,
    )
    from core.invoice_generator.models.context import RuntimeDataContext

    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    # 1. Orchestrator.process_excel_to_json returns ParseResult directly (with .document)
    dummy_json_path = tmp_path / "mock.json"
    dummy_result = ParseResult(dummy_json_path, "mock_stem", doc)

    orch = Orchestrator()
    with patch("core.orchestrator.run_data_parser", return_value=dummy_result) as mock_parser:
        res = orch.process_excel_to_json(tmp_path / "dummy.xlsx", tmp_path)
        assert res is dummy_result
        assert res.document is doc
        # Verify it still unpacks as 2-tuple for backwards compatibility
        path, stem = res
        assert path == dummy_json_path
        assert stem == "mock_stem"

    # 2. Orchestrator.generate_invoice passes InvoiceDocument to run_invoice_generation
    dummy_out_path = tmp_path / "out.xlsx"
    with patch("core.orchestrator.run_invoice_generation", return_value=dummy_out_path) as mock_gen:
        gen_res = orch.generate_invoice(
            json_path=dummy_json_path,
            output_path=dummy_out_path,
            template_dir=tmp_path,
            config_dir=tmp_path,
            input_data_dict=doc,
        )
        assert gen_res == dummy_out_path
        mock_gen.assert_called_once()
        sent_req: InvoiceGenerationRequest = mock_gen.call_args[0][0]
        assert sent_req.overrides.input_data_dict is doc

    # 3. _initialize_context with InvoiceDocument override keeps it as InvoiceDocument
    req_with_doc = InvoiceGenerationRequest(
        paths=InvoicePathConfig(input_data_path=dummy_json_path, output_path=dummy_out_path),
        overrides=ExplicitOverrides(input_data_dict=doc),
    )
    ctx_doc = _initialize_context(dummy_json_path, dummy_out_path, tmp_path, tmp_path, req_with_doc)
    assert isinstance(ctx_doc, GeneratorContext)
    assert ctx_doc.invoice_data is doc
    assert isinstance(ctx_doc.invoice_data, InvoiceDocument)

    # 4. _initialize_context with raw dict coerces to InvoiceDocument
    raw_payload = doc.to_dict()
    req_with_dict = InvoiceGenerationRequest(
        paths=InvoicePathConfig(input_data_path=dummy_json_path, output_path=dummy_out_path),
        overrides=ExplicitOverrides(input_data_dict=raw_payload),
    )
    ctx_dict = _initialize_context(dummy_json_path, dummy_out_path, tmp_path, tmp_path, req_with_dict)
    assert isinstance(ctx_dict.invoice_data, InvoiceDocument)
    assert ctx_dict.invoice_data.metadata.filename == doc.metadata.filename

    # 5. _initialize_context with file on disk when override is None
    from core.data_parser.util.serializer import Serializer
    dummy_json_file = tmp_path / "disk_input.json"
    dummy_json_file.write_text(Serializer.serialize_to_json(raw_payload), encoding="utf-8")
    req_with_file = InvoiceGenerationRequest(
        paths=InvoicePathConfig(input_data_path=dummy_json_file, output_path=dummy_out_path),
        overrides=ExplicitOverrides(input_data_dict=None),
    )
    ctx_file = _initialize_context(dummy_json_file, dummy_out_path, tmp_path, tmp_path, req_with_file)
    assert isinstance(ctx_file.invoice_data, InvoiceDocument)
    assert ctx_file.invoice_data.metadata.filename == doc.metadata.filename

    # 5b. _initialize_context fails fast on invalid JSON
    bad_json_file = tmp_path / "invalid.json"
    bad_json_file.write_text("{not valid json}", encoding="utf-8")
    req_bad = InvoiceGenerationRequest(
        paths=InvoicePathConfig(input_data_path=bad_json_file, output_path=dummy_out_path),
        overrides=ExplicitOverrides(input_data_dict=None),
    )
    with pytest.raises(json.JSONDecodeError):
        _initialize_context(bad_json_file, dummy_out_path, tmp_path, tmp_path, req_bad)

    # 6. RuntimeDataContext accepts InvoiceDocument
    runtime_ctx = RuntimeDataContext(invoice_data=doc, cli_args=None)
    assert runtime_ctx.invoice_data is doc


def test_source_normalizer_preserves_invoice_rows():
    """Step 3: Test that source normalizer accepts and preserves InvoiceRow Mapping objects."""
    from core.invoice_generator.mappers.source_normalizer import (
        normalize_source_to_rows,
        extract_cell_value,
    )

    row = InvoiceRow(col_po="PO-123", col_item="ITM-ABC")
    result = normalize_source_to_rows([row])
    assert len(result) == 1
    assert result[0]["col_po"] == "PO-123"

    extracted = extract_cell_value(row, "col_po")
    assert extracted == "PO-123"


def test_data_router_with_invoice_document(sample_metadata, sample_rows):
    """Step 4: Test that get_data_source_for_type routes types directly to InvoiceDocument methods."""
    from core.invoice_generator.resolvers.data_router import get_data_source_for_type

    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    # 1. Multi-table types -> doc.tables
    res_multi = get_data_source_for_type("processed_tables_multi", doc, "Invoice")
    assert res_multi is doc.tables

    # 2. summary_packing_list -> doc.get_single_table("per_po")
    res_summary = get_data_source_for_type("summary_packing_list", doc, "Summary")
    assert res_summary == doc.get_single_table("per_po")

    # 3. standard -> doc.get_single_table("standard")
    res_std = get_data_source_for_type("standard", doc, "Invoice")
    assert res_std == doc.get_single_table("standard")

    # 4. custom -> doc.get_single_table("custom")
    res_custom = get_data_source_for_type("custom", doc, "Invoice")
    assert res_custom == doc.get_single_table("custom")

    # 5. daf -> doc.get_single_table("daf")
    res_daf = get_data_source_for_type("daf", doc, "Invoice")
    assert res_daf == doc.get_single_table("daf")

    # 6. item_merged -> doc.get_single_table("item_merged")
    res_item_merged = get_data_source_for_type("item_merged", doc, "Invoice")
    assert res_item_merged == doc.get_single_table("item_merged")

    # Verify BaseProcessor description scan on InvoiceDocument
    from core.invoice_generator.processors.base_processor import SheetProcessor
    from core.invoice_generator.models.context import (
        ProcessorContext,
        ExcelIOContext,
        SheetConfigContext,
        RuntimeDataContext,
    )
    from unittest.mock import MagicMock

    class DummyProcessor(SheetProcessor):
        def process(self):
            return True

    io_ctx = ExcelIOContext(MagicMock(), MagicMock(), MagicMock(), MagicMock())
    cfg_ctx = SheetConfigContext(
        sheet_name="Test",
        sheet_config={"layout_config": {"structure": {"header_row": 5}}},
        data_source_indicator="standard",
    )
    data_ctx = RuntimeDataContext(invoice_data=doc, cli_args=None)
    proc_ctx = ProcessorContext(io=io_ctx, config=cfg_ctx, data=data_ctx)
    proc = DummyProcessor(proc_ctx)
    assert "BUFFALO LEATHER UPPER" in proc.all_global_descriptions
    assert "COW LEATHER LINING" in proc.all_global_descriptions


def test_multitable_footer_leather_summary_is_list_of_dicts(sample_metadata, sample_rows):
    """Step 4: Verify doc['footer_data']['leather_summary'] is a list of records and resolve_flat_footer_payload succeeds."""
    from core.invoice_generator.mappers import resolve_flat_footer_payload

    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=sample_metadata, tables=tables)

    footer_data = doc["footer_data"]
    assert "leather_summary" in footer_data
    assert isinstance(footer_data["leather_summary"], list)

    raw_gt = footer_data.get("grand_total", {})
    gt_payload = resolve_flat_footer_payload(raw_gt)
    gt_payload["leather_summary"] = footer_data.get("leather_summary", [])

    assert isinstance(gt_payload, dict)
    assert "leather_summary" in gt_payload
    assert isinstance(gt_payload["leather_summary"], list)


def test_invoice_metadata_extra_and_invalidate_caches(sample_metadata, sample_rows):
    """Test InvoiceMetadata extra fields, __setitem__, and InvoiceDocument.invalidate_caches."""
    meta = InvoiceMetadata.from_dict({
        "filename": "test.xlsx",
        "custom_extra_key": "custom_val",
        "pricing_net_weight": True,
    })
    assert meta["custom_extra_key"] == "custom_val"
    assert meta["pricing_net_weight"] is True
    assert "custom_extra_key" in meta

    # Test __setitem__
    meta["new_extra_key"] = 12345
    assert meta["new_extra_key"] == 12345
    meta_dict = meta.to_dict()
    assert meta_dict["new_extra_key"] == 12345
    assert meta_dict["custom_extra_key"] == "custom_val"

    # Test invalidate_caches
    row1, row2, row3 = sample_rows
    tables = [[row1, row2], [row3]]
    doc = InvoiceDocument(metadata=meta, tables=tables)

    # Force compute
    st = doc.get_single_table("standard")
    ft = doc.footers
    assert doc._cached_single_table is not None
    assert doc._cached_footers is not None

    # Invalidate
    doc.invalidate_caches()
    assert doc._cached_single_table is None
    assert doc._cached_footers is None
    assert doc._precomputed_single_table is None
    assert doc._precomputed_footer_data is None


def test_invoice_metadata_mapping_protocol(sample_metadata):
    """Test InvoiceMetadata Mapping inheritance, __iter__, __len__, and unpacking."""
    from collections.abc import Mapping
    doc = InvoiceDocument(metadata=sample_metadata, tables=[])
    meta = doc.metadata

    # 1. isinstance(doc.metadata, Mapping)
    assert isinstance(meta, Mapping)

    # 2. for k in doc.metadata
    keys = [k for k in meta]
    assert "filename" in keys
    assert "workbook_filename" in keys
    assert "client_prefix" in keys

    # 3. len(doc.metadata)
    assert len(meta) == len(keys)
    assert len(meta) > 0

    # 4. dict(doc.metadata)
    d = dict(meta)
    assert isinstance(d, dict)
    assert d["filename"] == meta.filename
    assert d["workbook_filename"] == meta.filename

    # 5. {**doc.metadata}
    unpacked = {**meta}
    assert unpacked == d

    # 6. extra fields preservation in Mapping protocol and from_dict
    meta_with_extra = InvoiceMetadata.from_dict({
        "filename": "custom.xlsx",
        "custom_tag": "tag123",
        "extra": {"nested_key": 999},
    })
    assert meta_with_extra["custom_tag"] == "tag123"
    assert meta_with_extra["nested_key"] == 999
    assert "custom_tag" in meta_with_extra
    assert "nested_key" in meta_with_extra
    unpacked_extra = {**meta_with_extra}
    assert unpacked_extra["custom_tag"] == "tag123"
    assert unpacked_extra["nested_key"] == 999


def test_invalidate_caches_clears_unconditionally(sample_metadata):
    """Test that invalidate_caches() unconditionally clears precomputed data so derived views compute from base rows."""
    precomputed = {"standard": [{"col_item": "MOCK"}]}
    precomputed_footer = {"grand_total": {"col_amount": 100}}

    doc = InvoiceDocument(
        metadata=sample_metadata,
        tables=[],
        _precomputed_single_table=precomputed,
        _precomputed_footer_data=precomputed_footer,
    )

    assert doc._precomputed_single_table is precomputed
    assert doc._precomputed_footer_data is precomputed_footer

    doc.invalidate_caches()

    # Precomputed caches are unconditionally cleared
    assert doc._precomputed_single_table is None
    assert doc._precomputed_footer_data is None

    # Since tables is empty, single table modes compute cleanly to empty
    assert doc.get_single_table("standard") == []







