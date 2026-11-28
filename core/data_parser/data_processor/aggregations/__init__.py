from collections.abc import Sequence
from typing import Any, Dict, Optional
from pydantic import BaseModel

from .engine import Aggregator, RowLike
from .reducers import (
    int_sum_reducer,
    decimal_sum_reducer,
    first_non_empty_reducer,
    first_value_reducer,
)
from .footers import calculate_footer_totals
from .serializer import format_aggregation_as_list
from .aggregations import (
    finalize_standard_aggregation,
    finalize_item_merged_aggregation,
    aggregate_standard_by_po_item_price,
    aggregate_custom_by_po_item,
    aggregate_by_item_merge_po,
    calculate_leather_summary,
    aggregate_per_po_with_pallets,
    execute_strategy,
)
from .daf import (
    perform_DAF_compounding,
    DAFCompoundingResult,
    FinalDAFResultType,
)
from .schema import (
    INVOICE_LINE_ITEM_COLUMNS,
    INVOICE_FOOTER_COLUMNS,
    PricingColumn,
)


def derive_views_from_standard(
    std_list: Sequence[RowLike],
    decimals_map: Optional[Dict[str, int]] = None,
    chunk_size: int = 2,
    item_separator: str = "/",
    line_separator: str = "\n",
) -> Dict[str, Any]:
    """Derives custom, pallet manifest, daf, and item_merged views purely by summing standard rows."""
    cust_map: Dict[Any, Dict[str, Any]] = {}
    aggregate_custom_by_po_item(std_list, cust_map, decimals_map=decimals_map)
    cust_list = format_aggregation_as_list(cust_map)
    pallets_list = [r.model_dump() if isinstance(r, BaseModel) else dict(r) for r in std_list]

    daf_list = perform_DAF_compounding(
        cust_list,
        chunk_size=chunk_size,
        item_separator=item_separator,
        line_separator=line_separator,
        decimals_map=decimals_map,
    )

    item_merged_map: Dict[Any, Dict[str, Any]] = {}
    if cust_list:
        aggregate_by_item_merge_po(cust_list, item_merged_map, decimals_map=decimals_map)
        item_merged_list = format_aggregation_as_list(item_merged_map)
    else:
        item_merged_list = []

    return {
        "standard": std_list,
        "custom": cust_list,
        "manifest_by_pallet_per_po": pallets_list,
        "daf": daf_list,
        "item_merged": item_merged_list,
    }


def build_aggregations(
    data: Sequence[RowLike],
    decimals_map: Optional[Dict[str, int]] = None,
    chunk_size: int = 2,
    item_separator: str = "/",
    line_separator: str = "\n",
    pricing_column: PricingColumn = "col_qty_sf",
) -> Dict[str, Any]:
    data = [r for r in data if r]
    std_map: Dict[Any, Dict[str, Any]] = {}
    aggregate_standard_by_po_item_price(
        data, std_map, decimals_map=decimals_map, pricing_column=pricing_column
    )
    std_list = format_aggregation_as_list(std_map)

    return derive_views_from_standard(
        std_list,
        decimals_map=decimals_map,
        chunk_size=chunk_size,
        item_separator=item_separator,
        line_separator=line_separator,
    )


run_aggregation_pipeline = build_aggregations

__all__ = [
    "Aggregator",
    "int_sum_reducer",
    "decimal_sum_reducer",
    "first_value_reducer",
    "first_non_empty_reducer",
    "calculate_footer_totals",
    "format_aggregation_as_list",
    "finalize_standard_aggregation",
    "finalize_item_merged_aggregation",
    "aggregate_standard_by_po_item_price",
    "aggregate_custom_by_po_item",
    "aggregate_by_item_merge_po",
    "calculate_leather_summary",
    "aggregate_per_po_with_pallets",
    "perform_DAF_compounding",
    "DAFCompoundingResult",
    "FinalDAFResultType",
    "build_aggregations",
    "execute_strategy",
    "derive_views_from_standard",
    "run_aggregation_pipeline",
    "INVOICE_LINE_ITEM_COLUMNS",
    "INVOICE_FOOTER_COLUMNS",
]
