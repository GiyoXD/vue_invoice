from decimal import Decimal
import pytest
from core.models.invoice_document import InvoiceDocument
from core.services import AdjustmentService


def test_adjustment_service_net_weight_pricing(golden_invoice):
    doc = golden_invoice
    r0 = doc.detail_rows[0]
    expected_amount = r0.col_net * Decimal("2.00")
    # Clear col_qty_sf to verify net-weight default injection
    r0.col_qty_sf = Decimal(0)

    AdjustmentService.apply_net_weight_pricing(doc, global_unit_price=Decimal("2.0"))

    assert doc.metadata.pricing_net_weight is True
    assert r0.col_unit_price == Decimal("2.00")
    assert r0.col_amount == expected_amount
    assert r0.col_qty_sf == Decimal("0.00")


def test_adjustment_service_price_adjustments(golden_invoice):
    doc = golden_invoice
    base_total = doc.footer_data.grand_total.col_amount

    AdjustmentService.apply_price_adjustments(doc, [["Discount", -100.0]])

    assert doc.price_adjustment == [["Discount", -100.0]]
    assert doc.footer_data.grand_total.col_amount == base_total - Decimal("100.00")

    # Verify standard aggregations were updated pro-rata
    st = doc.aggregations.standard
    total_agg_amount = sum(r.col_amount for r in st)
    assert total_agg_amount == doc.footer_data.grand_total.col_amount


def test_adjustment_service_respects_customer_decimals(golden_invoice):
    custom_decimals = {"col_amount": 3, "col_unit_price": 6}
    doc = golden_invoice.model_copy(update={"customer_decimals": custom_decimals})

    AdjustmentService.apply_net_weight_pricing(doc, global_unit_price=Decimal("2.5"))
    r0 = doc.detail_rows[0]
    assert r0.col_amount == (r0.col_net * Decimal("2.5")).quantize(Decimal("0.001"))

    AdjustmentService.apply_price_adjustments(doc, [["Discount", -100.0]])
    st = doc.aggregations.standard
    for row in st:
        parts = str(row.col_unit_price).split(".")
        if len(parts) == 2:
            assert len(parts[1]) <= 6


def test_price_adjustments_sync_custom_material_sums_with_daf(golden_invoice):
    from core.data_parser.data_processor import build_aggregations, calculate_all_footers
    from core.models import Aggregations, InvoiceMetadata, InvoiceRow

    rows = [
        InvoiceRow(col_po="PO-1", col_item="I-1", col_desc="BUFFALO LEATHER A", col_qty_sf=Decimal("100.00"), col_unit_price=Decimal("1.00"), col_amount=Decimal("100.00")),
        InvoiceRow(col_po="PO-2", col_item="I-2", col_desc="BUFFALO LEATHER B", col_qty_sf=Decimal("100.00"), col_unit_price=Decimal("1.00"), col_amount=Decimal("100.00")),
        InvoiceRow(col_po="PO-3", col_item="I-3", col_desc="COW LEATHER C", col_qty_sf=Decimal("100.01"), col_unit_price=Decimal("1.00"), col_amount=Decimal("100.01")),
    ]
    aggs = build_aggregations(rows)
    footers = calculate_all_footers([rows])
    doc = InvoiceDocument(
        metadata=InvoiceMetadata(filename="split_check.xlsx"),
        detail_tables=[rows],
        aggregations=Aggregations.model_validate(aggs),
        footer_data=footers,
    )

    AdjustmentService.apply_price_adjustments(doc, [["Rebate", -1.0]])

    custom_rows = doc.aggregations.custom
    daf_by_mat = {r.material_type: r.col_amount for r in doc.aggregations.daf}
    custom_buffalo = sum(r.col_amount for r in custom_rows if "BUFFALO" in r.col_desc.upper())
    custom_normal = sum(r.col_amount for r in custom_rows if "BUFFALO" not in r.col_desc.upper())

    assert len(custom_rows) == 3
    assert set(daf_by_mat.keys()) == {"buffalo", "normal"}
    assert custom_buffalo == daf_by_mat["buffalo"]
    assert custom_normal == daf_by_mat["normal"]
    assert custom_buffalo + custom_normal == doc.footer_data.grand_total.col_amount

    golden_doc = golden_invoice.model_copy(deep=True)
    AdjustmentService.apply_price_adjustments(golden_doc, [["Rebate", -100.0]])
    g_daf = {r.material_type: r.col_amount for r in golden_doc.aggregations.daf}
    g_buffalo = sum(r.col_amount for r in golden_doc.aggregations.custom if "BUFFALO" in r.col_desc.upper())
    g_normal = sum(r.col_amount for r in golden_doc.aggregations.custom if "BUFFALO" not in r.col_desc.upper())
    assert g_buffalo == g_daf["buffalo"]
    assert g_normal == g_daf["normal"]

