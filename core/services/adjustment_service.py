import decimal
import logging
from typing import Any, Dict, List, Optional, Union

from core.utils.normalization import quantize_decimal, normalize_table_types
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS, InvoiceDocument
from core.models.invoice_row import _DECIMAL_FIELDS

logger = logging.getLogger(__name__)


def _is_ghost_row(row: Dict[str, Any]) -> bool:
    """Check if a row is an empty Buffalo ghost row (col_amount == 0 and col_qty_sf == 0)."""
    try:
        amt = float(row.get("col_amount", 0))
        qty = float(row.get("col_qty_sf", 0))
        return amt == 0 and qty == 0
    except (ValueError, TypeError):
        return False


def _convert_to_decimal(val: Any) -> Optional[decimal.Decimal]:
    """Safely convert value to Decimal."""
    if val is None or val == "":
        return None
    try:
        return decimal.Decimal(str(val).strip())
    except (decimal.InvalidOperation, ValueError, TypeError):
        return None


def _apply_to_row_list(
    rows: List[Dict[str, Any]],
    adjustment_value: Union[decimal.Decimal, float],
    amt_decimals: int = 2,
    price_decimals: int = 4,
    decimals_map: Optional[Dict[str, int]] = None,
    pricing_net_weight: bool = False,
) -> None:
    """
    Distribute adjustment_value pro-rata across eligible rows that contain col_amount,
    updating col_unit_price when possible. Empty ghost rows and non-positive amounts are excluded.
    """
    if not rows or adjustment_value == 0:
        return

    eff_decimals = {
        **DEFAULT_CUSTOMER_DECIMALS,
        "col_amount": amt_decimals,
        "col_unit_price": price_decimals,
        **(decimals_map or {}),
    }

    # Filter out empty ghost rows
    candidate_rows = [r for r in rows if "col_amount" in r and not _is_ghost_row(r)]
    if not candidate_rows:
        return

    eligible_rows = []
    for r in candidate_rows:
        amt = _convert_to_decimal(r["col_amount"])
        if amt is not None and amt > 0:
            eligible_rows.append(r)

    if not eligible_rows:
        return

    orig_is_str = {id(r): isinstance(r.get("col_amount"), str) for r in eligible_rows}
    orig_price_is_str = {id(r): isinstance(r.get("col_unit_price"), str) for r in eligible_rows}

    for row in eligible_rows:
        for field in _DECIMAL_FIELDS:
            if field in row and row[field] is not None:
                row[field] = _convert_to_decimal(row[field])

    sum_eligible = sum((r["col_amount"] for r in eligible_rows), decimal.Decimal(0))
    if sum_eligible <= 0:
        return

    adj_dec = quantize_decimal(decimal.Decimal(str(adjustment_value)), places=amt_decimals)

    target_total = sum_eligible + adj_dec

    for row in eligible_rows:
        orig_amt = row["col_amount"]
        row["col_amount_original"] = orig_amt
        share = quantize_decimal(adj_dec * (orig_amt / sum_eligible), places=amt_decimals)
        row["col_amount"] = orig_amt + share

    current_sum = sum((r["col_amount"] for r in eligible_rows), decimal.Decimal(0))
    remainder = target_total - current_sum
    if remainder != decimal.Decimal(0):
        largest_row = max(eligible_rows, key=lambda r: r["col_amount_original"])
        largest_row["col_amount"] = largest_row["col_amount"] + remainder

    for row in eligible_rows:
        row["col_discount"] = quantize_decimal(row["col_amount"] - row["col_amount_original"], places=amt_decimals)
        qty_sf = _convert_to_decimal(row.get("col_qty_sf"))
        qty_net = _convert_to_decimal(row.get("col_net"))
        if pricing_net_weight:
            qty = qty_net if (qty_net is not None and qty_net > 0) else (qty_sf if (qty_sf is not None and qty_sf > 0) else decimal.Decimal(0))
        else:
            qty = qty_sf if (qty_sf is not None and qty_sf > 0) else (qty_net if (qty_net is not None and qty_net > 0) else decimal.Decimal(0))
        if qty > 0 and "col_unit_price" in row:
            unit_price = quantize_decimal(row["col_amount"] / qty, places=price_decimals)
            row["col_unit_price"] = str(round(float(unit_price), price_decimals)) if orig_price_is_str.get(id(row)) else unit_price
        if orig_is_str.get(id(row)):
            row["col_amount"] = str(round(float(row["col_amount"]), amt_decimals))


class AdjustmentService:
    """Domain service for managing invoice pricing overrides and post-aggregation price adjustments."""

    @staticmethod
    def apply_net_weight_pricing(doc: InvoiceDocument, global_unit_price: float) -> None:
        """
        Injects col_unit_price, col_amount, and default col_qty_sf into doc.detail_tables
        based on col_net and user-provided unit price. Updates doc.metadata.pricing_net_weight.
        """
        doc.metadata.pricing_net_weight = True
        price = decimal.Decimal(str(global_unit_price))
        injected_count = 0
        eff_decimals = {**DEFAULT_CUSTOMER_DECIMALS, **(doc.customer_decimals or {})}
        price_dec = eff_decimals.get("col_unit_price", 2)
        amt_dec = eff_decimals.get("col_amount", 2)
        sf_dec = eff_decimals.get("col_qty_sf", 2)

        for table in doc.detail_tables:
            for row in table:
                net_dec = _convert_to_decimal(row.col_net)
                if net_dec is not None and net_dec > 0:
                    row.col_net = net_dec
                    amt = net_dec * price
                    row.col_unit_price = quantize_decimal(price, places=price_dec)
                    row.col_amount = quantize_decimal(amt, places=amt_dec)
                    if not row.col_qty_sf:
                        row.col_qty_sf = quantize_decimal(decimal.Decimal("0.00"), places=sf_dec)
                    injected_count += 1
            normalize_table_types(table, decimals_map=eff_decimals)

        logger.info(
            f"[AdjustmentService] Injected unit_price={price} into {injected_count} rows across {len(doc.detail_tables)} tables."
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

        # 1. Pro-rata distribution across aggregations lists
        for rows in doc.aggregations.all_views:
            if rows:
                _apply_to_row_list(
                    rows,
                    total_adjustment,
                    amt_decimals=amt_decimals,
                    price_decimals=price_decimals,
                    decimals_map=eff_decimals,
                    pricing_net_weight=pricing_net,
                )

        # 2. Update Footer Totals
        gt = doc.footer_data.grand_total
        adj_dec = quantize_decimal(total_adjustment, places=amt_decimals)
        gt.col_amount = gt.col_amount + adj_dec

        # Pro-rata distribution across table totals if multiple tables exist
        table_totals = doc.footer_data.table_totals
        if len(table_totals) == 1:
            table_totals[0].col_amount += adj_dec
        elif len(table_totals) > 1:
            sum_table_amt = sum((t.col_amount for t in table_totals), decimal.Decimal(0))
            if sum_table_amt > 0:
                t_added = decimal.Decimal(0)
                for i, t in enumerate(table_totals):
                    if i == len(table_totals) - 1:
                        t_share = adj_dec - t_added
                    else:
                        t_share = quantize_decimal(adj_dec * (t.col_amount / sum_table_amt), places=amt_decimals)
                        t_added += t_share
                    t.col_amount += t_share
            else:
                table_totals[0].col_amount += adj_dec

        logger.info(
            f"[AdjustmentService] Successfully applied {len(valid_adjustments)} price adjustments (Total: {total_adjustment})"
        )
