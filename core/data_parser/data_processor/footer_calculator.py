import logging
from decimal import Decimal
from typing import Any
from core.models.invoice_document import FooterData
from core.models.invoice_row import InvoiceRow
from .aggregations import (
    aggregate_standard_by_po_item_price,
    calculate_leather_summary,
    calculate_footer_totals,
)
from .aggregations.schema import PricingColumn

logger = logging.getLogger(__name__)

StandardMap = dict[tuple[Any, Any, Any, str | None], dict[str, Any]]


def _allocate_split_group_amounts(
    global_std: StandardMap,
    table_std: list[StandardMap],
    pricing_column: PricingColumn,
) -> None:
    """
    A (PO, Item, Price, Desc) group spread over several tables is rounded once on the invoice
    but once per table here. Give the leftover cents to the table holding the largest share of
    that group so the per-table totals add up to the grand total exactly.
    """
    for key, group in global_std.items():
        holders = [m[key] for m in table_std if key in m]
        if len(holders) < 2:
            continue
        diff = group.get("col_amount", Decimal(0)) - sum(
            (h.get("col_amount", Decimal(0)) for h in holders), Decimal(0)
        )
        if diff:
            largest = max(holders, key=lambda h: h.get(pricing_column, Decimal(0)))
            largest["col_amount"] = largest.get("col_amount", Decimal(0)) + diff


def calculate_all_footers(
    processed_tables: list[list[InvoiceRow]],
    decimals_map: dict[str, int] | None = None,
    pricing_column: PricingColumn = "col_qty_sf",
) -> FooterData:
    """
    Orchestrates the calculation of all footer and addon data from processed tables.

    Returns a FooterData model containing:
        - table_totals: List of footer totals per table.
        - grand_total: Overall grand totals across all tables.
        - leather_summary: Summary records of COW and BUFFALO leather types.
    """
    merged_rows: list[InvoiceRow] = [row for table in processed_tables for row in table]

    global_std: StandardMap = aggregate_standard_by_po_item_price(
        merged_rows, {}, decimals_map=decimals_map, pricing_column=pricing_column
    )
    table_std: list[StandardMap] = [
        aggregate_standard_by_po_item_price(
            t, {}, decimals_map=decimals_map, pricing_column=pricing_column
        )
        for t in processed_tables
    ]
    _allocate_split_group_amounts(global_std, table_std, pricing_column)
    std_rows = list(global_std.values())

    logger.debug("--- Calculating Add-on Data ---")

    # Calculate leather summary (BUFFALO vs COW) across all tables
    raw_leather_summary: dict[str, dict[str, Any]] = calculate_leather_summary(std_rows, decimals_map=decimals_map)
    leather_records: list[dict[str, Any]] = []
    for l_type, l_data in raw_leather_summary.items():
        pallet_count = l_data.get('col_pallet_count') or 0
        qty_sf = l_data.get('col_qty_sf') or Decimal(0)
        p_cnt = int(pallet_count)
        if p_cnt == 0 and qty_sf == 0:
            continue

        record: dict[str, Any] = {
            "leather_type": l_type,
            "col_pallet_count": p_cnt,
            "multiple": "S" if p_cnt != 1 else "",
            "col_qty_pcs": int(l_data.get('col_qty_pcs') or 0),
            "col_qty_sf": l_data.get('col_qty_sf') or Decimal(0),
            "col_net": l_data.get('col_net') or Decimal(0),
            "col_gross": l_data.get('col_gross') or Decimal(0),
            "col_cbm": l_data.get('col_cbm') or Decimal(0),
        }
        leather_records.append(record)
    logger.debug(f"Leather Summary: {leather_records}")

    # --- Calculate Footer Data ---
    logger.debug("--- Calculating Footer Data ---")

    # Calculate per-table totals
    table_totals: list[dict[str, Any]] = [
        calculate_footer_totals(list(m.values()), decimals_map=decimals_map)
        for m in table_std
    ]

    # Calculate grand total (merged across all tables)
    grand_total: dict[str, Any] = calculate_footer_totals(std_rows, decimals_map=decimals_map)
    logger.debug(f"Grand Total Footer: {grand_total}")

    return FooterData.model_validate({
        "table_totals": table_totals,
        "grand_total": grand_total,
        "leather_summary": leather_records,
    })
