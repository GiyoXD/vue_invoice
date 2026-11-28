import decimal
import logging
from typing import Any, Dict, List, Optional

from core.data_parser.data_processor.aggregations import derive_views_from_standard
from core.utils.normalization import quantize_decimal, normalize_table_types
from core.models.aggregation_row import AggregationRow
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS, InvoiceDocument

logger = logging.getLogger(__name__)


def _is_ghost_row(row: AggregationRow) -> bool:
    """Check if a row is an empty Buffalo ghost row (col_amount == 0 and col_qty_sf == 0)."""
    return row.col_amount == 0 and row.col_qty_sf == 0


def _apply_to_row_list(
    rows: List[AggregationRow],
    adjustment_value: decimal.Decimal,
    amt_decimals: int = 2,
    price_decimals: int = 4,
    pricing_net_weight: bool = False,
) -> None:
    """
    Distribute adjustment_value pro-rata across eligible rows that contain col_amount,
    updating col_unit_price when possible. Empty ghost rows and non-positive amounts are excluded.
    """
    if not rows or adjustment_value == 0:
        return

    eligible_rows = [
        r for r in rows
        if not _is_ghost_row(r)
        and r.col_amount > 0
    ]
    if not eligible_rows:
        return

    sum_eligible = sum((r.col_amount for r in eligible_rows), decimal.Decimal(0))
    if sum_eligible <= 0:
        return

    rounded_adjustment = quantize_decimal(adjustment_value, places=amt_decimals)
    if rounded_adjustment == 0:
        return

    unit = decimal.Decimal(10) ** -amt_decimals
    total_units = int((rounded_adjustment / unit).to_integral_value(rounding=decimal.ROUND_HALF_UP))

    # Largest Remainder (Hamilton) allocation keeps each row within 1 cent of its pro-rata share.
    base_units: List[int] = []
    remainders: List[tuple[decimal.Decimal, decimal.Decimal, int]] = []
    for idx, row in enumerate(eligible_rows):
        orig_amt = row.col_amount
        row.col_amount_original = orig_amt
        exact_units = decimal.Decimal(total_units) * (orig_amt / sum_eligible)
        floored = int(exact_units.to_integral_value(rounding=decimal.ROUND_DOWN))
        base_units.append(floored)
        remainders.append((abs(exact_units - floored), orig_amt, idx))

    diff_units = total_units - sum(base_units)
    if diff_units != 0:
        step = 1 if diff_units > 0 else -1
        remainders.sort(key=lambda item: (item[0], item[1]), reverse=True)
        for _, _, idx in remainders[:abs(diff_units)]:
            base_units[idx] += step

    for idx, row in enumerate(eligible_rows):
        share = base_units[idx] * unit
        row.col_amount = row.col_amount_original + share
        row.col_discount = share
        qty_sf = row.col_qty_sf
        qty_net = row.col_net
        if pricing_net_weight:
            qty = qty_net if qty_net > 0 else (qty_sf if qty_sf > 0 else decimal.Decimal(0))
        else:
            qty = qty_sf if qty_sf > 0 else (qty_net if qty_net > 0 else decimal.Decimal(0))
        if qty > 0:
            row.col_unit_price = quantize_decimal(row.col_amount / qty, places=price_decimals)


class AdjustmentService:
    """Domain service for managing invoice pricing overrides and post-aggregation price adjustments."""

    @staticmethod
    def apply_net_weight_pricing(doc: InvoiceDocument, global_unit_price: decimal.Decimal) -> None:
        """
        Injects col_unit_price, col_amount, and default col_qty_sf into doc.detail_tables
        based on col_net and user-provided unit price. Updates doc.metadata.pricing_net_weight.
        """
        doc.metadata.pricing_net_weight = True
        injected_count = 0
        eff_decimals = {**DEFAULT_CUSTOMER_DECIMALS, **(doc.customer_decimals or {})}
        price_dec = eff_decimals.get("col_unit_price", 2)
        amt_dec = eff_decimals.get("col_amount", 2)
        sf_dec = eff_decimals.get("col_qty_sf", 2)

        for table in doc.detail_tables:
            for row in table:
                if row.col_net > 0:
                    amt = row.col_net * global_unit_price
                    row.col_unit_price = quantize_decimal(global_unit_price, places=price_dec)
                    row.col_amount = quantize_decimal(amt, places=amt_dec)
                    if not row.col_qty_sf:
                        row.col_qty_sf = quantize_decimal(decimal.Decimal(0), places=sf_dec)
                    injected_count += 1
            normalize_table_types(table, decimals_map=eff_decimals)

        logger.info(
            f"[AdjustmentService] Injected unit_price={global_unit_price} into {injected_count} rows across {len(doc.detail_tables)} tables."
        )

    @staticmethod
    def apply_price_adjustments(
        doc: InvoiceDocument,
        price_adjustments: Optional[List[List[Any]]]
    ) -> None:
        """
        Distributes adjustment values pro-rata across eligible rows in aggregations,
        updates grand_total and table_totals footers, and stores price_adjustment.
        """
        if not price_adjustments:
            doc.price_adjustment = []
            return

        total_adjustment = decimal.Decimal(0)
        valid_adjustments: List[List[Any]] = []

        for adj in price_adjustments:
            if len(adj) >= 2:
                try:
                    desc = str(adj[0])
                    val = decimal.Decimal(str(adj[1]))
                    if val != 0:
                        total_adjustment += val
                        valid_adjustments.append([desc, float(val)])
                except (decimal.InvalidOperation, ValueError, TypeError):
                    logger.warning(f"[AdjustmentService] Skipping invalid adjustment entry: {adj}")

        doc.price_adjustment = valid_adjustments

        if total_adjustment == 0:
            return

        eff_decimals = {**DEFAULT_CUSTOMER_DECIMALS, **(doc.customer_decimals or {})}
        amt_decimals = eff_decimals.get("col_amount", 2)
        price_decimals = eff_decimals.get("col_unit_price", 4)
        pricing_net = bool(getattr(doc.metadata, "pricing_net_weight", False))

        # 1. Allocate pro-rata once on standard, then derive upper views purely by sum
        #    so custom material subtotals and daf buckets stay bit-identical.
        if doc.aggregations.standard:
            _apply_to_row_list(
                doc.aggregations.standard,
                total_adjustment,
                amt_decimals=amt_decimals,
                price_decimals=price_decimals,
                pricing_net_weight=pricing_net,
            )
            derived = derive_views_from_standard(
                doc.aggregations.standard,
                decimals_map=eff_decimals,
                chunk_size=doc.metadata.DAF_chunk_size,
                item_separator=doc.metadata.DAF_intra_separator,
                line_separator=doc.metadata.DAF_inter_separator,
            )
            doc.aggregations.custom = derived["custom"]
            doc.aggregations.manifest_by_pallet_per_po = derived["manifest_by_pallet_per_po"]
            doc.aggregations.daf = derived["daf"]
            doc.aggregations.item_merged = derived["item_merged"]

        # 2. Update Footer Totals
        gt = doc.footer_data.grand_total
        rounded_adjustment = quantize_decimal(total_adjustment, places=amt_decimals)
        gt.col_amount = gt.col_amount + rounded_adjustment

        # Pro-rata distribution across table totals if multiple tables exist
        table_totals = doc.footer_data.table_totals
        if len(table_totals) == 1:
            table_totals[0].col_amount += rounded_adjustment
        elif len(table_totals) > 1:
            sum_table_amt = sum((t.col_amount for t in table_totals), decimal.Decimal(0))
            if sum_table_amt > 0:
                t_added = decimal.Decimal(0)
                for i, t in enumerate(table_totals):
                    if i == len(table_totals) - 1:
                        t_share = rounded_adjustment - t_added
                    else:
                        t_share = quantize_decimal(rounded_adjustment * (t.col_amount / sum_table_amt), places=amt_decimals)
                        t_added += t_share
                    t.col_amount += t_share
            else:
                table_totals[0].col_amount += rounded_adjustment

        logger.info(
            f"[AdjustmentService] Successfully applied {len(valid_adjustments)} price adjustments (Total: {total_adjustment})"
        )
