from decimal import Decimal
import pytest

from core.data_parser import data_processor
from core.data_parser.data_processor.aggregations import finalize_standard_aggregation
from core.models.invoice_row import InvoiceRow


@pytest.fixture
def raw_data():
    return [
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_unit_price=Decimal("2.00"),
            col_qty_sf=Decimal("100"),
            col_amount=Decimal("200"),
            col_desc="BUFFALO LEATHER",
            col_net=Decimal("50"),
            col_cbm=Decimal("1.2"),
            col_dc="DC-NORTH",
        ),
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_unit_price=Decimal("2.00"),
            col_qty_sf=Decimal("50"),
            col_amount=Decimal("100"),
            col_desc="BUFFALO LEATHER",
            col_net=Decimal("25"),
            col_cbm=Decimal("0.6"),
            col_dc="DC-NORTH",
        ),
    ]


def test_standard_aggregation():
    global_map = {}
    base_row = InvoiceRow(
        col_po="A1",
        col_item="I1",
        col_qty_sf=Decimal("100.5"),
        col_cbm_raw="1x2x3",
        col_unit_price=Decimal("1.5"),
        col_amount=Decimal("150.75"),
    )
    data = [base_row, base_row.model_copy()]

    res = data_processor.aggregate_standard_by_po_item_price(data, global_map)
    expected_key = ("A1", "I1", Decimal("1.5"), None)
    assert expected_key in res
    assert res[expected_key]["col_qty_sf"] == Decimal("201.0")
    assert res[expected_key]["col_amount"] == Decimal("301.50")


def test_col_dc_aggregation():
    data = [
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_unit_price=Decimal("10.0"),
            col_desc="Desc A",
            col_qty_sf=Decimal("50.0"),
            col_amount=Decimal("500.0"),
            col_net=Decimal("100.0"),
            col_cbm=Decimal("1.5"),
            col_dc="DC-NORTH",
            col_pallet_count=1,
            col_qty_pcs=100,
            col_gross=Decimal("110.0"),
        ),
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_unit_price=Decimal("10.0"),
            col_desc="Desc A",
            col_qty_sf=Decimal("30.0"),
            col_amount=Decimal("300.0"),
            col_net=Decimal("60.0"),
            col_cbm=Decimal("0.9"),
            col_dc="",
            col_pallet_count=1,
            col_qty_pcs=60,
            col_gross=Decimal("66.0"),
        ),
    ]

    std_map = {}
    data_processor.aggregate_standard_by_po_item_price(data, std_map)
    key = ("PO1", "ITEM1", Decimal("10.0"), "Desc A")
    assert key in std_map
    assert std_map[key].get("col_dc") == "DC-NORTH"

    cust_map = {}
    data_processor.aggregate_custom_by_po_item(data, cust_map)
    cust_key = ("PO1", "ITEM1", None, "Desc A")
    assert cust_key in cust_map
    assert cust_map[cust_key].get("col_dc") == "DC-NORTH"

    pallet_agg = data_processor.aggregate_per_po_with_pallets(data)
    assert len(pallet_agg) == 1
    assert pallet_agg[0].get("col_dc") == "DC-NORTH"

    daf_res = data_processor.perform_DAF_compounding(data)
    assert len(daf_res) == 1
    assert daf_res[0].get("col_dc") == "DC-NORTH"
    assert daf_res[0].get("material_type") == "normal"


def test_execute_strategy_standard_and_custom(raw_data):
    # Standard: default list
    res_std = data_processor.execute_strategy("standard", raw_data)
    assert isinstance(res_std, list)
    assert len(res_std) == 1
    assert res_std[0]["col_po"] == "PO1"
    assert res_std[0]["col_item"] == "ITEM1"
    assert res_std[0]["col_qty_sf"] == Decimal("150.00")
    assert res_std[0]["col_amount"] == Decimal("300.00")

    # Standard: return_raw=True
    res_std_raw = data_processor.execute_strategy("standard", raw_data, return_raw=True)
    assert isinstance(res_std_raw, dict)
    std_key = ("PO1", "ITEM1", Decimal("2.00"), "BUFFALO LEATHER")
    assert std_key in res_std_raw
    assert res_std_raw[std_key]["col_qty_sf"] == Decimal("150.00")
    assert res_std_raw[std_key]["col_amount"] == Decimal("300.00")

    # Custom: default list
    res_cust = data_processor.execute_strategy("custom", raw_data)
    assert isinstance(res_cust, list)
    assert len(res_cust) == 1
    assert res_cust[0]["col_po"] == "PO1"
    assert res_cust[0]["col_item"] == "ITEM1"
    assert res_cust[0]["col_qty_sf"] == Decimal("150.00")
    assert res_cust[0]["col_amount"] == Decimal("300.00")

    # Custom: return_raw=True
    res_cust_raw = data_processor.execute_strategy("custom", raw_data, return_raw=True)
    assert isinstance(res_cust_raw, dict)
    cust_key = ("PO1", "ITEM1", None, "BUFFALO LEATHER")
    assert cust_key in res_cust_raw
    assert res_cust_raw[cust_key]["col_qty_sf"] == Decimal("150.00")
    assert res_cust_raw[cust_key]["col_amount"] == Decimal("300.00")

    # Item merged from raw data
    res_merged_raw = data_processor.execute_strategy("item_merged", raw_data)
    assert isinstance(res_merged_raw, list)
    assert len(res_merged_raw) == 1
    assert res_merged_raw[0]["col_item"] == "ITEM1"
    assert res_merged_raw[0]["col_po"] == "PO1"
    assert res_merged_raw[0]["col_qty_sf"] == Decimal("150.00")

    # Item merged from pre-aggregated custom list
    res_merged_cust = data_processor.execute_strategy("item_merged", res_cust)
    assert isinstance(res_merged_cust, list)
    assert len(res_merged_cust) == 1
    assert res_merged_cust[0]["col_item"] == "ITEM1"
    assert res_merged_cust[0]["col_po"] == "PO1"
    assert res_merged_cust[0]["col_qty_sf"] == Decimal("150.00")


def test_execute_strategy_case_insensitivity_and_aliases(raw_data):
    # 'STANDARD' uppercase
    res_std = data_processor.execute_strategy("STANDARD", raw_data)
    assert isinstance(res_std, list)
    assert len(res_std) == 1

    # 'custom' lowercase
    res_cust = data_processor.execute_strategy("custom", raw_data)
    assert isinstance(res_cust, list)
    assert len(res_cust) == 1

    # 'pallets' and 'manifest_by_pallet_per_po'
    res_pallets = data_processor.execute_strategy("pallets", raw_data)
    res_manifest = data_processor.execute_strategy("manifest_by_pallet_per_po", raw_data)
    assert isinstance(res_pallets, list)
    assert isinstance(res_manifest, list)
    assert res_pallets == res_manifest

    # 'daf' (and case insensitive 'DAF')
    res_daf = data_processor.execute_strategy("daf", raw_data)
    res_daf_upper = data_processor.execute_strategy("DAF", raw_data)
    assert isinstance(res_daf, list)
    assert res_daf == res_daf_upper

    # 'leather_summary'
    res_leather = data_processor.execute_strategy("leather_summary", raw_data)
    assert isinstance(res_leather, dict)
    assert "BUFFALO" in res_leather
    assert "COW" in res_leather
    assert res_leather["BUFFALO"]["col_qty_sf"] == Decimal("150.00")


def test_execute_strategy_invalid_name(raw_data):
    with pytest.raises(ValueError, match="Unknown aggregation strategy"):
        data_processor.execute_strategy("non_existent_strategy", raw_data)


def test_run_aggregation_pipeline():
    pipeline_data = [
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_unit_price=Decimal("2.00"),
            col_qty_sf=Decimal("100"),
            col_amount=Decimal("200"),
            col_desc="BUFFALO LEATHER",
            col_net=Decimal("50"),
            col_cbm=Decimal("1.2"),
            col_dc="DC1",
        ),
        InvoiceRow(
            col_po="PO2",
            col_item="ITEM2",
            col_unit_price=Decimal("3.00"),
            col_qty_sf=Decimal("50"),
            col_amount=Decimal("150"),
            col_desc="COW LEATHER",
            col_net=Decimal("25"),
            col_cbm=Decimal("0.8"),
            col_dc="DC2",
        ),
    ]
    res = data_processor.run_aggregation_pipeline(pipeline_data)
    expected_keys = {"standard", "custom", "manifest_by_pallet_per_po", "daf", "item_merged"}
    assert set(res.keys()) == expected_keys
    assert len(res["standard"]) == 2
    assert len(res["custom"]) == 2
    assert len(res["manifest_by_pallet_per_po"]) == 2
    assert len(res["item_merged"]) == 2
    assert len(res["daf"]) >= 1

    # Empty input: []
    res_empty = data_processor.run_aggregation_pipeline([])
    assert set(res_empty.keys()) == expected_keys
    assert res_empty["standard"] == []
    assert res_empty["custom"] == []
    assert res_empty["manifest_by_pallet_per_po"] == []
    assert res_empty["item_merged"] == []
    assert len(res_empty["daf"]) == 1
    assert res_empty["daf"][0]["material_type"] == "normal"
    assert res_empty["daf"][0]["col_qty_sf"] == Decimal("0.00")


def test_standard_aggregation_deferred_finalization():
    table1 = [
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_unit_price=Decimal("2.00"),
            col_qty_sf=Decimal("100.00"),
            col_amount=Decimal("200.00"),
            col_desc="BUFFALO LEATHER",
        )
    ]
    table2 = [
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_unit_price=Decimal("2.00"),
            col_qty_sf=Decimal("50.00"),
            col_amount=Decimal("100.00"),
            col_desc="BUFFALO LEATHER",
        )
    ]
    global_map = {}
    data_processor.aggregate_standard_by_po_item_price(table1, global_map, finalize=False)
    data_processor.aggregate_standard_by_po_item_price(table2, global_map, finalize=False)
    finalize_standard_aggregation(global_map)

    expected_key = ("PO1", "ITEM1", Decimal("2.00"), "BUFFALO LEATHER")
    assert expected_key in global_map
    assert global_map[expected_key]["col_qty_sf"] == Decimal("150.00")
    assert global_map[expected_key]["col_amount"] == Decimal("300.00")


def test_item_merged_aggregation_negative_sf_returns():
    return_data = [
        InvoiceRow(
            col_po="PO1",
            col_item="ITEM1",
            col_qty_sf=Decimal("-50.00"),
            col_amount=Decimal("-100.00"),
        ),
        InvoiceRow(
            col_po="PO2",
            col_item="ITEM2",
            col_qty_sf=Decimal("0"),
            col_amount=Decimal("0"),
        ),
    ]
    global_map = {}
    res = data_processor.aggregate_by_item_merge_po(return_data, global_map)

    return_key = ("ITEM1",)
    zero_key = ("ITEM2",)
    assert return_key in res
    assert res[return_key]["col_unit_price"] == Decimal("2.0000")
    assert zero_key in res
    assert res[zero_key]["col_unit_price"] == Decimal("0")
