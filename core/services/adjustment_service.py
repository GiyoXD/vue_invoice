import decimal
import logging
from typing import Any, Dict, List, Optional

from core.models.invoice_document import InvoiceDocument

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
    adjustment_value: float,
    amt_decimals: int = 2,
    price_decimals: int = 4,
) -> None:
    """
    Distribute adjustment_value pro-rata across eligible rows that contain col_amount,
    updating col_unit_price when possible. Empty ghost rows and non-positive amounts are excluded.
    """
    if not rows or adjustment_value == 0:
        return

    # Filter out empty ghost rows
    candidate_rows = [r for r in rows if "col_amount" in r and not _is_ghost_row(r)]
    if not candidate_rows:
        return

    eligible_rows = []
    for r in candidate_rows:
        try:
            if float(r["col_amount"]) > 0:
                eligible_rows.append(r)
        except (ValueError, TypeError):
            continue

    if not eligible_rows:
        for r in candidate_rows:
            try:
                amt = float(r["col_amount"])
                if amt != 0:
                    eligible_rows.append(r)
            except (ValueError, TypeError):
                continue

    if not eligible_rows:
        return

    sum_eligible = sum(float(r["col_amount"]) for r in eligible_rows)
    if sum_eligible <= 0:
        return

    total_added = 0.0
    n = len(eligible_rows)

    for i, row in enumerate(eligible_rows):
        current_val = float(row["col_amount"])
        if i == n - 1:
            # Last eligible row gets remainder to prevent rounding drift
            share = round(adjustment_value - total_added, amt_decimals)
        else:
            share = round(adjustment_value * (current_val / sum_eligible), amt_decimals)
            total_added += share

        new_amt_str = str(round(current_val + share, amt_decimals))
        row["col_amount"] = new_amt_str

        qty = 0.0
        val_qty = row.get("col_qty_sf")
        if val_qty is not None:
            try:
                qty = float(val_qty)
            except (ValueError, TypeError):
                qty = 0.0
        if qty == 0.0:
            val_net = row.get("col_net")
            if val_net is not None:
                try:
                    qty = float(val_net)
                except (ValueError, TypeError):
                    qty = 0.0
        if qty > 0 and "col_unit_price" in row:
            row["col_unit_price"] = str(round(float(new_amt_str) / qty, price_decimals))


class AdjustmentService:
    """Domain service for managing invoice pricing overrides and post-aggregation price adjustments."""

    @staticmethod
    def apply_net_weight_pricing(doc: InvoiceDocument, global_unit_price: float) -> None:
        """
        Injects col_unit_price, col_amount, and default col_qty_sf into doc.tables
        based on col_net and user-provided unit price. Updates doc.metadata.pricing_net_weight.
        """
        doc.metadata.pricing_net_weight = True
        price = decimal.Decimal(str(global_unit_price))
        amt_decimals = doc.customer_decimals.get("col_amount", 2)
        quantize_exp = decimal.Decimal(10) ** -amt_decimals
        injected_count = 0

        for table in doc.tables:
            for row in table:
                if row.col_net:
                    net_dec = _convert_to_decimal(row.col_net)
                    if net_dec is not None and net_dec > 0:
                        amt = (net_dec * price).quantize(
                            quantize_exp, rounding=decimal.ROUND_HALF_UP
                        )
                        row.col_unit_price = price
                        row.col_amount = amt
                        if not row.col_qty_sf:
                            row.col_qty_sf = decimal.Decimal("0.00")
                        injected_count += 1

        logger.info(
            f"[AdjustmentService] Injected unit_price={price} into {injected_count} rows across {len(doc.tables)} tables."
        )

    @staticmethod
    def apply_price_adjustments(
        doc: InvoiceDocument,
        price_adjustments: Optional[List[List[Any]]]
    ) -> None:
        """
        Distributes adjustment values pro-rata across eligible rows in single_table,
        updates grand_total and table_totals footers, and stores price_adjustment.
        """
        if not price_adjustments:
            doc.price_adjustment = []
            return

        total_adjustment = 0.0
        valid_adjustments: List[List[Any]] = []

        for adj in price_adjustments:
            if isinstance(adj, (list, tuple)) and len(adj) >= 2:
                try:
                    desc = str(adj[0])
                    val = float(adj[1])
                    if val != 0:
                        total_adjustment += val
                        valid_adjustments.append([desc, val])
                except (ValueError, TypeError):
                    logger.warning(f"[AdjustmentService] Skipping invalid adjustment entry: {adj}")

        doc.price_adjustment = valid_adjustments

        if total_adjustment == 0:
            return

        amt_decimals = doc.customer_decimals.get("col_amount", 2)
        price_decimals = doc.customer_decimals.get("col_unit_price", 4)

        # 1. Pro-rata distribution across single_table lists
        for rows in doc.single_table.all_views:
            if rows:
                _apply_to_row_list(
                    rows,
                    total_adjustment,
                    amt_decimals=amt_decimals,
                    price_decimals=price_decimals,
                )

        # 2. Update Footer Totals
        gt = doc.footer_data.grand_total
        adj_dec = decimal.Decimal(str(round(total_adjustment, amt_decimals)))
        quantize_exp = decimal.Decimal(10) ** -amt_decimals
        try:
            gt.col_amount = (gt.col_amount + adj_dec).quantize(quantize_exp, rounding=decimal.ROUND_HALF_UP)
        except (decimal.InvalidOperation, ValueError, TypeError):
            pass

        for table_total in doc.footer_data.table_totals:
            try:
                table_total.col_amount = (table_total.col_amount + adj_dec).quantize(quantize_exp, rounding=decimal.ROUND_HALF_UP)
                break
            except (decimal.InvalidOperation, ValueError, TypeError):
                pass

        logger.info(
            f"[AdjustmentService] Successfully applied {len(valid_adjustments)} price adjustments (Total: {total_adjustment})"
        )
