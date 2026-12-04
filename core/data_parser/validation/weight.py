import logging
import decimal
from typing import List, Dict, Any, Optional
from ..raw_row import RawInvoiceRow
from .exceptions import DataValidationError

logger = logging.getLogger(__name__)


def validate_weight_integrity(
    data_rows: List[RawInvoiceRow],
    table_id_str: Optional[str] = None,
    monitor: Optional[Any] = None,
    ignore_tare_warning: bool = False,
    column_mapping: Optional[Dict[str, str]] = None,
):
    """
    Strict validation to ensure Gross Weight is always strictly bigger than Net Weight.
    Also verifies that the Tare weight (Gross - Net) is consistent across rows.
    """
    table_context = f" in {table_id_str}" if table_id_str else ""
    prefix = f"[validate_weight_integrity{table_context}]"

    mapped_cols = set(column_mapping or {})
    has_net = "col_net" in mapped_cols or any(row.col_net is not None for row in data_rows)
    has_gross = "col_gross" in mapped_cols or any(row.col_gross is not None for row in data_rows)

    if not (has_net and has_gross):
        logger.debug(f"{prefix} Net or Gross column missing, skipping integrity check.")
        return

    reference_tare: Optional[decimal.Decimal] = None
    tare_mismatches: List[str] = []

    for idx, row in enumerate(data_rows):
        net_val = row.col_net
        gross_val = row.col_gross

        # Skip if both are missing (legitimate filler or spacer row)
        if net_val is None and gross_val is None:
            continue

        row_num = row.row_num if row.row_num is not None else idx + 1

        # Unpaired weights are forbidden
        if net_val is None or gross_val is None:
            if gross_val is None:
                error_msg = f"Row {row_num}: Missing Gross Weight (Net = {net_val:.2f})"
            else:
                error_msg = f"Row {row_num}: Missing Net Weight (Gross = {gross_val:.2f})"
            logger.error(f"{prefix} {error_msg}")
            raise DataValidationError(error_msg)

        # Skip header/footer rows where BOTH are 0
        if net_val == 0 and gross_val == 0:
            continue

        # Validation 1: Strict Positivity Constraint (Gross > Net)
        if gross_val <= net_val:
            error_msg = f"Row {row_num}: Gross <= Net (Net = {net_val:.2f}, Gross = {gross_val:.2f})"
            logger.error(f"{prefix} {error_msg}")
            raise DataValidationError(error_msg)

        # Validation 2: Tare Weight Consistency
        current_tare = gross_val - net_val

        if reference_tare is None:
            reference_tare = current_tare
            po_val = row.col_po or "Unknown PO"
            item_val = row.col_item or "Unknown Item"
            row_id_str = f"PO [{po_val}] / Item [{item_val}]"
            logger.debug(f"{prefix} Established reference tare weight: {reference_tare} from {row_id_str}")
        else:
            if current_tare != reference_tare:
                expected_gross = net_val + reference_tare
                error_msg = f"Row {row_num}: Tare mismatch (expected Gross = {expected_gross:.2f}, but found {gross_val:.2f})"
                if not ignore_tare_warning:
                    logger.error(f"{prefix} {error_msg}")
                    tare_mismatches.append(error_msg)
                else:
                    logger.warning(f"{prefix} Ignored: {error_msg}")
                    if monitor:
                        table_prefix = f"[{table_id_str}] " if table_id_str else ""
                        monitor.log_warning(f"{table_prefix}Ignored: {error_msg}")

    if tare_mismatches:
        raise DataValidationError("\n".join(tare_mismatches), bypassable_kinds=("tare",))
