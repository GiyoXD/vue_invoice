from decimal import Decimal
import pytest
from typing import Dict, Any

from core.invoice_generator.mappers import (
    TableDataMapper,
    MappedTableData,
    TableBinding,
    InvoiceMode,
    resolve_static_placeholders,
    populate_static_content,
    extract_summaries,
    format_pallet_counts
)


def test_helpers_populate_static_content():
    """Verify resolve_static_placeholders and populate_static_content sequence."""
    data_rows = [{"col_item": "dynamic1"}, {"col_item": "dynamic2"}]
    static_payload = {"col_static": ["Static1", "{col_desc_fallback}"]}

    resolved_static = resolve_static_placeholders(
        static_payload=static_payload,
        desc_fallback_str="Standard Desc"
    )
    assert resolved_static["col_static"][1] == "Standard Desc"

    populate_static_content(
        data_rows=data_rows,
        static_payload=resolved_static
    )

    # Values should be merged into col_static
    assert data_rows[0]["col_static"] == "Static1"
    assert data_rows[1]["col_static"] == "Standard Desc"

    # Test extending rows if we have more static values than data rows
    data_rows_short = [{"col_item": "dynamic1"}]
    static_payload_long = {"col_static": ["Static1", "Static2"]}
    populate_static_content(
        data_rows=data_rows_short,
        static_payload=static_payload_long
    )
    assert len(data_rows_short) == 2
    assert data_rows_short[0]["col_static"] == "Static1"
    assert data_rows_short[1]["col_static"] == "Static2"


def test_helpers_extract_summaries():
    """Verify that extract_summaries reads leather, weight, and pallet totals from typed FooterData."""
    from core.models.invoice_document import FooterData, FooterTotals

    leather_rows = [{"leather_type": "COW", "col_pallet_count": 4}]
    footer_data = FooterData(
        leather_summary=leather_rows,
        weight_summary={"net": 100.0, "gross": 110.0},
        grand_total=FooterTotals(col_pallet_count=4),
    )
    l, w, p = extract_summaries(footer_data=footer_data)
    assert l == leather_rows
    assert w == {"net": 100.0, "gross": 110.0}
    assert p == 4

    footer_grand = FooterData(grand_total=FooterTotals(col_pallet_count=10))
    _, _, p = extract_summaries(footer_grand)
    assert p == 10

    footer_multi = FooterData(
        table_totals=[
            FooterTotals(col_pallet_count=3),
            FooterTotals(col_pallet_count=5),
        ]
    )
    _, _, p0 = extract_summaries(footer_multi)
    _, _, p1 = extract_summaries(footer_multi, table_key="1")
    assert p0 == 3
    assert p1 == 5


def test_helpers_format_pallet_counts():
    """Verify that format_pallet_counts carries values forward for vertical merging."""
    data_rows = [
        {"col_item": "Item 1", "col_pallet_count": "1-5"},
        {"col_item": "Item 2", "col_pallet_count": 0},
        {"col_item": "Item 3", "col_pallet_count": "2-5"}
    ]
    format_pallet_counts(
        data_rows=data_rows,
        num_data_rows=3,
        pallet_col_id="col_pallet_count"
    )

    assert data_rows[0]["col_pallet_count"] == "1-5"
    assert data_rows[1]["col_pallet_count"] == "1-5"
    assert data_rows[2]["col_pallet_count"] == "2-5"


def test_table_binding_single_input_mapping():
    """Verify single-input TableBinding construction and mapper resolution."""
    from core.invoice_generator.mappers import TableBinding, TableDataMapper

    data_config = {
        "data_source": [{"col_item": "leather_bag"}],
        "mapping_rules": {"col_item": {"column": "col_item"}}
    }
    context_config = {"DAF_mode": False}

    binding = TableBinding.from_bundles(data_config, context_config)
    assert binding.data == [{"col_item": "leather_bag"}]

    mapper = TableDataMapper(binding=binding)
    assert mapper.binding is binding
    assert mapper.data_source == binding.data


def test_populate_static_content_empty_data_rows():
    """Verify resolve_static_placeholders + populate_static_content when data_rows is initially empty."""
    data_rows = []
    static_payload = {"col_static": ["VENDOR#:", "Des: {col_desc_fallback}", "MADE IN CAMBODIA"]}

    resolved_static = resolve_static_placeholders(
        static_payload=static_payload,
        desc_fallback_str="Standard Cow Leather"
    )

    populate_static_content(
        data_rows=data_rows,
        static_payload=resolved_static
    )

    assert len(data_rows) == 3
    assert data_rows[0]["col_static"] == "VENDOR#:"
    assert data_rows[1]["col_static"] == "Des: Standard Cow Leather"
    assert data_rows[2]["col_static"] == "MADE IN CAMBODIA"


def test_price_adjustment_flag_behavior():
    """Verify price adjustment modifies amounts and mapping works without _price_adjust."""
    from core.invoice_generator.mappers.transforms import prepare_data_rows
    from core.models.aggregation_row import AggregationRow
    from core.services.adjustment_service import _apply_to_row_list

    rows = [AggregationRow(col_amount=Decimal("100.0"), col_qty_sf=Decimal("10"), col_unit_price=Decimal("10.0"))]
    _apply_to_row_list(rows, Decimal("10.0"))

    assert rows[0].col_amount == Decimal("110.00")

    mapping_rules = {
        "col_amount": {"column": "col_amount"},
        "col_unit_price": {"column": "col_unit_price"},
        "col_qty_sf": {"column": "col_qty_sf"}
    }
    data_rows, _ = prepare_data_rows(
        data_source=rows,
        dynamic_mapping_rules=mapping_rules,
    )
    assert len(data_rows) == 1
    assert data_rows[0]["col_amount"] == Decimal("110.00")


def test_table_data_mapper_properties():
    """Verify TableDataMapper property delegation."""
    # Property delegation
    mapper_std = TableDataMapper(TableBinding(mode=InvoiceMode("standard")))
    assert mapper_std.mode.invoice_format == "standard"
    assert mapper_std.mode.DAF_mode is False
    assert mapper_std.mode.custom_mode is False
    assert mapper_std.mode.item_merged_mode is False

    mapper_daf = TableDataMapper(TableBinding(mode=InvoiceMode("daf")))
    assert mapper_daf.mode.invoice_format == "daf"
    assert mapper_daf.mode.DAF_mode is True
    assert mapper_daf.mode.custom_mode is False
    assert mapper_daf.mode.item_merged_mode is False

    mapper_custom = TableDataMapper(TableBinding(mode=InvoiceMode("custom")))
    assert mapper_custom.mode.invoice_format == "custom"
    assert mapper_custom.mode.custom_mode is True
    assert mapper_custom.mode.DAF_mode is False
    assert mapper_custom.mode.item_merged_mode is False

    mapper_merged = TableDataMapper(TableBinding(mode=InvoiceMode("item_merged")))
    assert mapper_merged.mode.invoice_format == "item_merged"
    assert mapper_merged.mode.item_merged_mode is True


def test_bundle_factories_format_alias():
    """Verify bundle factories handle format='daf' alias."""
    from core.invoice_generator.mappers import TableBinding

    data_config = {"data_source": []}

    # format="daf" alias works across factories
    mapper_daf = TableDataMapper.create_from_bundles(data_config, {"format": "daf"})
    assert mapper_daf.mode.invoice_format == "daf"
    assert mapper_daf.mode.DAF_mode is True

    binding_daf = TableBinding.from_bundles(data_config, {"format": "daf"})
    assert binding_daf.mode.invoice_format == "daf"
    assert binding_daf.mode.DAF_mode is True


def test_binding_resolution_pipeline():
    """Verify TableBinding resolution pipeline and mode properties."""
    from core.invoice_generator.mappers import TableBinding

    data_config = {
        "data_source": [{"col_item": "leather_bag"}],
        "mapping_rules": {"col_item": {"column": "col_item"}}
    }
    context_config = {"custom_mode": False}

    binding = TableBinding.from_bundles(data_config, context_config)
    assert binding.mode.custom_mode is False
    assert binding.mode.invoice_format == "standard"

    resolved = binding.map()
    assert isinstance(resolved, MappedTableData)
    assert resolved.num_data_rows == 1
    assert resolved.data_rows[0]["col_item"] == "leather_bag"


def test_table_data_mapper_mode_properties():
    """Verify TableDataMapper.mode always reflects the resolved mode."""
    mapper_default = TableDataMapper()
    assert mapper_default.mode.invoice_format == "standard"

    mapper_daf = TableDataMapper(TableBinding(mode=InvoiceMode("daf")))
    assert mapper_daf.mode.invoice_format == "daf"

    mapper_custom = TableDataMapper(TableBinding(mode=InvoiceMode("custom")))
    assert mapper_custom.mode.invoice_format == "custom"

    mapper_merged = TableDataMapper(TableBinding(mode=InvoiceMode("item_merged")))
    assert mapper_merged.mode.invoice_format == "item_merged"

    data_config = {"data_source": [{"col_po": "PO-1"}]}
    binding = TableBinding.from_bundles(data_config, {"format": "daf"})
    mapper_from_binding = TableDataMapper(binding=binding)
    assert mapper_from_binding.mode.invoice_format == "daf"


def test_invoice_mode_from_context_removed():
    """Verify InvoiceMode.from_context has been eliminated completely."""
    assert not hasattr(InvoiceMode, "from_context")


def test_table_data_mapper_explicit_invoice_mode():
    """Verify TableDataMapper and TableBinding respect explicitly passed InvoiceMode."""
    mode = InvoiceMode(invoice_format="daf", pricing_basis="net_weight")
    data_config = {"data_source": [{"col_po": "PO-100", "col_desc": "Leather"}]}
    
    mapper = TableDataMapper.create_from_bundles(data_config=data_config, mode=mode)
    assert mapper.mode is mode
    assert mapper.mode.invoice_format == "daf"
    assert mapper.mode.pricing_net_weight is True
    assert mapper.mode.pricing_basis == "net_weight"


def test_table_data_mapper_with_typed_invoice_document():
    """Verify TableDataMapper works with typed InvoiceDocument without dict-attribute crashes."""
    from core.models import InvoiceDocument, InvoiceMetadata, InvoiceRow
    
    meta = InvoiceMetadata(filename="sample.xlsx", pricing_net_weight=True)
    doc = InvoiceDocument(metadata=meta, detail_tables=[[InvoiceRow(col_po="PO-1", col_desc="Bag")]])
    
    mode = InvoiceMode(
        invoice_format="standard",
        pricing_basis="net_weight" if doc.metadata.pricing_net_weight else "sqft"
    )
    
    data_config = {"data_source": [r.model_dump(by_alias=True, exclude_none=True) for r in doc.detail_rows]}
    context_config = {"invoice_data": doc}
    
    mapper = TableDataMapper.create_from_bundles(
        data_config=data_config,
        context_config=context_config,
        mode=mode
    )
    resolved = mapper.map()
    assert resolved.num_data_rows == 1
    assert mapper.mode.pricing_net_weight is True

