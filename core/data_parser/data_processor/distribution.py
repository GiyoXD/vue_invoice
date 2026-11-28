import logging
import decimal
from typing import List, Dict, Optional, Tuple
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS
from ..raw_row import RawInvoiceRow
from ..validation import DataValidationError
from core.utils.normalization import quantize_decimal

logger = logging.getLogger(__name__)


# Custom exception for data processing errors.
# Subclasses DataValidationError so callers catching that base class see these too.
class ProcessingError(DataValidationError):
    """Raised when a pipeline step cannot proceed due to bad/missing data."""
    pass

def inject_net_weight_pricing(tables: List[List[RawInvoiceRow]], global_unit_price: decimal.Decimal) -> List[List[RawInvoiceRow]]:
    """
    For 'net' pricing mode: injects col_unit_price, col_amount, and col_qty_sf
    from col_net and the user-provided global unit price.
    """
    prefix = "[inject_net_weight_pricing]"
    injected_count = 0

    for table in tables:
        for row in table:
            net_dec = row.col_net
            if net_dec is not None and net_dec > 0:
                price_dec = DEFAULT_CUSTOMER_DECIMALS.get('col_unit_price', 2)
                amt_dec = DEFAULT_CUSTOMER_DECIMALS.get('col_amount', 2)
                sf_dec = DEFAULT_CUSTOMER_DECIMALS.get('col_qty_sf', 2)
                row.col_unit_price = quantize_decimal(global_unit_price, places=price_dec)
                row.col_amount = quantize_decimal(net_dec * global_unit_price, places=amt_dec)
                if row.col_qty_sf is None:
                    row.col_qty_sf = quantize_decimal(decimal.Decimal(0), places=sf_dec)
                injected_count += 1

    logger.info(f"{prefix} Injected unit_price={global_unit_price} into {injected_count} rows across {len(tables)} tables.")
    return tables


def _distribute_column_values(
    col_name: str,
    col_values: List[Optional[decimal.Decimal]],
    basis_values: List[Optional[decimal.Decimal]],
    col_places: int,
) -> List[Optional[decimal.Decimal]]:
    """Distributes non-zero values in one column across subsequent zero/empty rows."""
    prefix = "[distribute_values]"
    num_rows = len(col_values)
    processed_col_values: List[Optional[decimal.Decimal]] = [None] * num_rows
    dist_precision = decimal.Decimal(10) ** -col_places
    tolerance = dist_precision / decimal.Decimal(2)

    i = 0
    while i < num_rows:
        current_val_dec = col_values[i]
        if current_val_dec is None or current_val_dec == decimal.Decimal(0):
            if processed_col_values[i] is None:
                processed_col_values[i] = decimal.Decimal(0)
            i += 1
            continue

        log_row_context = f"{prefix} Col '{col_name}', Row index {i}"
        processed_col_values[i] = current_val_dec

        j = i + 1
        distribution_rows_indices: List[int] = []
        while j < num_rows:
            next_original_val_dec = col_values[j]
            if next_original_val_dec is not None and next_original_val_dec != decimal.Decimal(0):
                break

            distribution_rows_indices.append(j)
            if basis_values[j] is None:
                logger.warning(f"{log_row_context}: Lookahead index {j} has MISSING basis. Will assign 0 later.")
            j += 1

        if not distribution_rows_indices:
            i += 1
            continue

        block_indices = [i] + distribution_rows_indices
        total_basis_in_block = decimal.Decimal(0)
        valid_basis_pairs: List[Tuple[int, decimal.Decimal]] = []
        for k in block_indices:
            basis_val = basis_values[k]
            if basis_val is not None and basis_val > 0:
                total_basis_in_block += basis_val
                valid_basis_pairs.append((k, basis_val))

        if total_basis_in_block <= 0 or not valid_basis_pairs:
            for k in distribution_rows_indices:
                if processed_col_values[k] is None:
                    processed_col_values[k] = decimal.Decimal(0)
            i = j
            continue

        if len(valid_basis_pairs) == 1:
            k, _ = valid_basis_pairs[0]
            processed_col_values[k] = current_val_dec
            distributed_sum_check = current_val_dec
        else:
            unit = decimal.Decimal(10) ** -col_places
            target_total = quantize_decimal(current_val_dec, places=col_places)
            total_units = int((target_total / unit).to_integral_value(rounding=decimal.ROUND_HALF_UP))

            base_units: List[int] = []
            remainders: List[Tuple[decimal.Decimal, decimal.Decimal, int]] = []
            for pos, (_, basis_val) in enumerate(valid_basis_pairs):
                exact_units = decimal.Decimal(total_units) * basis_val / total_basis_in_block
                floored = int(exact_units.to_integral_value(rounding=decimal.ROUND_DOWN))
                base_units.append(floored)
                remainders.append((abs(exact_units - floored), basis_val, pos))

            diff_units = total_units - sum(base_units)
            if diff_units != 0:
                step = 1 if diff_units > 0 else -1
                remainders.sort(key=lambda item: (item[0], item[1]), reverse=True)
                for _, _, pos in remainders[:abs(diff_units)]:
                    base_units[pos] += step

            distributed_sum_check = decimal.Decimal(0)
            for pos, (k, _) in enumerate(valid_basis_pairs):
                val = quantize_decimal(decimal.Decimal(base_units[pos]) * unit, places=col_places)
                processed_col_values[k] = val
                distributed_sum_check += val

        valid_indices = {k for k, _ in valid_basis_pairs}
        for k in block_indices:
            if k not in valid_indices:
                processed_col_values[k] = decimal.Decimal(0)

        diff = abs(distributed_sum_check - current_val_dec)
        if not diff <= tolerance:
            logger.warning(f"{log_row_context}: Distribution Check potentially FAILED for block. Diff: {diff:.10f}")

        i = j

    return processed_col_values


def distribute_values(
    raw_data: List[RawInvoiceRow],
    columns_to_distribute: List[str],
    basis_column: str,
    decimals_map: Optional[Dict[str, int]] = None,
) -> List[RawInvoiceRow]:
    """
    Distributes values in specified columns based on proportions in the basis column.
    """
    if decimals_map is None:
        decimals_map = DEFAULT_CUSTOMER_DECIMALS
    prefix = "[distribute_values]"
    logger.debug(f"{prefix} Starting value distribution process.")

    if not raw_data:
        logger.warning(f"{prefix} Received empty raw_data list. Skipping distribution.")
        return []

    processed_data = raw_data

    if not basis_column.startswith('col_'):
        raise ValueError(f"basis_column must be col_-prefixed, got '{basis_column}'. Fix the call site.")

    if not any(getattr(row, basis_column) is not None for row in processed_data):
        logger.error(f"{prefix} Basis column '{basis_column}' not found in any row. Cannot distribute.")
        raise ProcessingError(f"Basis column '{basis_column}' not found for distribution.")

    valid_columns_to_distribute = []
    if columns_to_distribute:
        for col in columns_to_distribute:
            if not col.startswith('col_'):
                raise ValueError(f"columns_to_distribute entry must be col_-prefixed, got '{col}'. Fix the call site.")
            if any(getattr(row, col) is not None for row in processed_data):
                valid_columns_to_distribute.append(col)
            else:
                logger.warning(f"{prefix} Column '{col}' not found in any row. Skipping.")
    else:
        logger.info(f"{prefix} No columns specified in 'columns_to_distribute' list. Skipping distribution.")
        return processed_data

    if not valid_columns_to_distribute:
        logger.warning(f"{prefix} No valid columns found to perform distribution on. Requested: {columns_to_distribute}")
        return processed_data

    num_rows = len(processed_data)
    logger.info(f"{prefix} Starting value distribution for columns: {valid_columns_to_distribute} based on '{basis_column}' ({num_rows} rows).")

    # Basis column is already Decimal from normalization — read directly
    basis_values_dec: List[Optional[decimal.Decimal]] = [
        getattr(row, basis_column) for row in processed_data
    ]
    logger.debug(f"{prefix} Pre-converted basis values (first 10): {basis_values_dec[:10]}")

    for col_name in valid_columns_to_distribute:
        logger.debug(f"{prefix} Processing column for distribution: '{col_name}'")

        # Values already Decimal from normalization — read directly
        current_col_values_dec: List[Optional[decimal.Decimal]] = [
            getattr(row, col_name) for row in processed_data
        ]
        col_places = decimals_map.get(col_name, DEFAULT_CUSTOMER_DECIMALS.get(col_name, 2))
        processed_col_values = _distribute_column_values(
            col_name, current_col_values_dec, basis_values_dec, col_places
        )

        raw_attr = f"{col_name}_raw"
        for idx, row in enumerate(processed_data):
            if processed_col_values[idx] is not None:
                cur_val = getattr(row, col_name)
                if cur_val is not None and hasattr(row, raw_attr) and getattr(row, raw_attr) is None:
                    setattr(row, raw_attr, str(cur_val) if raw_attr == "col_cbm_raw" else cur_val)
                setattr(row, col_name, processed_col_values[idx])

    logger.info(f"{prefix} Value distribution processing COMPLETED for all requested columns.")
    return processed_data
