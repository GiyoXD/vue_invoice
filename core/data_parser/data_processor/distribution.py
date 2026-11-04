import logging
import decimal
from typing import List, Dict, Any, Optional
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS
from ..util.converters import DataConverter
from ..validation import DataValidationError
from core.utils.normalization import quantize_decimal

_convert_to_decimal = DataConverter.convert_to_decimal



# Custom exception for data processing errors.
# Subclasses DataValidationError so callers catching that base class see these too.
class ProcessingError(DataValidationError):
    """Raised when a pipeline step cannot proceed due to bad/missing data."""
    pass

def inject_net_weight_pricing(tables: List[List[Dict[str, Any]]], global_unit_price: float) -> List[List[Dict[str, Any]]]:
    """
    For 'net' pricing mode: injects col_unit_price, col_amount, and col_qty_sf
    from col_net and the user-provided global unit price.
    """
    prefix = "[inject_net_weight_pricing]"
    price = decimal.Decimal(str(global_unit_price))
    injected_count = 0

    for table in tables:
        if not isinstance(table, list):
            continue
        for row in table:
            net_val = row.get('col_net')
            if net_val is not None:
                net_dec = _convert_to_decimal(net_val)
                if net_dec is not None:
                    row['col_net'] = net_dec
                    if net_dec > 0:
                        price_dec = DEFAULT_CUSTOMER_DECIMALS.get('col_unit_price', 2)
                        amt_dec = DEFAULT_CUSTOMER_DECIMALS.get('col_amount', 2)
                        sf_dec = DEFAULT_CUSTOMER_DECIMALS.get('col_qty_sf', 2)
                        row['col_unit_price'] = quantize_decimal(price, places=price_dec)
                        row['col_amount'] = quantize_decimal(net_dec * price, places=amt_dec)
                        if row.get('col_qty_sf') is None:
                            row['col_qty_sf'] = quantize_decimal(decimal.Decimal('0.00'), places=sf_dec)
                        injected_count += 1

    logging.info(f"{prefix} Injected unit_price={price} into {injected_count} rows across {len(tables)} tables.")
    return tables


def distribute_values(
    raw_data: List[Dict[str, Any]],
    columns_to_distribute: List[str],
    basis_column: str,
    decimals_map: Optional[Dict[str, int]] = None,
) -> List[Dict[str, Any]]:
    """
    Distributes values in specified columns based on proportions in the basis column.
    """
    if decimals_map is None:
        decimals_map = DEFAULT_CUSTOMER_DECIMALS
    prefix = "[distribute_values]"
    logging.debug(f"{prefix} Starting value distribution process.")

    if not raw_data:
        logging.warning(f"{prefix} Received empty raw_data list. Skipping distribution.")
        return []

    processed_data = raw_data

    if not basis_column.startswith('col_'):
        raise ValueError(f"basis_column must be col_-prefixed, got '{basis_column}'. Fix the call site.")

    if not any(basis_column in row for row in processed_data):
        logging.error(f"{prefix} Basis column '{basis_column}' not found in any row. Cannot distribute.")
        raise ProcessingError(f"Basis column '{basis_column}' not found for distribution.")

    valid_columns_to_distribute = []
    if columns_to_distribute:
        for col in columns_to_distribute:
            if not col.startswith('col_'):
                raise ValueError(f"columns_to_distribute entry must be col_-prefixed, got '{col}'. Fix the call site.")
            if any(col in row for row in processed_data):
                valid_columns_to_distribute.append(col)
            else:
                logging.warning(f"{prefix} Column '{col}' not found in any row. Skipping.")
    else:
        logging.info(f"{prefix} No columns specified in 'columns_to_distribute' list. Skipping distribution.")
        return processed_data

    if not valid_columns_to_distribute:
        logging.warning(f"{prefix} No valid columns found to perform distribution on. Requested: {columns_to_distribute}")
        return processed_data

    num_rows = len(processed_data)
    logging.info(f"{prefix} Starting value distribution for columns: {valid_columns_to_distribute} based on '{basis_column}' ({num_rows} rows).")

    # Basis column is already Decimal from normalization — read directly
    basis_values_dec: List[Optional[decimal.Decimal]] = [
        row.get(basis_column) for row in processed_data
    ]
    logging.debug(f"{prefix} Pre-converted basis values (first 10): {basis_values_dec[:10]}")

    for col_name in valid_columns_to_distribute:
        logging.debug(f"{prefix} Processing column for distribution: '{col_name}'")

        # Values already Decimal from normalization — read directly
        current_col_values_dec: List[Optional[decimal.Decimal]] = [
            row.get(col_name) for row in processed_data
        ]

        processed_col_values: List[Optional[decimal.Decimal]] = [None] * num_rows

        i = 0
        while i < num_rows:
            current_val_dec = current_col_values_dec[i]
            log_row_context = f"{prefix} Col '{col_name}', Row index {i}"

            if current_val_dec is not None and current_val_dec != decimal.Decimal(0):
                processed_col_values[i] = current_val_dec

                j = i + 1 
                distribution_rows_indices = []
                while j < num_rows:
                     next_original_val_dec = current_col_values_dec[j]
                     if next_original_val_dec is not None and next_original_val_dec != decimal.Decimal(0):
                          break

                     basis_for_j = basis_values_dec[j]
                     distribution_rows_indices.append(j)
                     if basis_for_j is None:
                         logging.warning(f"{log_row_context}: Lookahead index {j} has MISSING basis. Will assign 0 later.")
                     j += 1

                if distribution_rows_indices:
                    block_indices = [i] + distribution_rows_indices
                    total_basis_in_block = decimal.Decimal(0)
                    indices_with_valid_basis = []

                    for k in block_indices:
                        basis_val = basis_values_dec[k]
                        if basis_val is not None and basis_val > 0:
                            total_basis_in_block += basis_val
                            indices_with_valid_basis.append(k)

                    if total_basis_in_block > 0 and indices_with_valid_basis:
                         distributed_sum_check = decimal.Decimal(0)
                         col_places = decimals_map.get(col_name, DEFAULT_CUSTOMER_DECIMALS.get(col_name, 2))
                         dist_precision = decimal.Decimal(10) ** -col_places

                         num_valid_indices = len(indices_with_valid_basis)
                         
                         if num_valid_indices == 1:
                             k = indices_with_valid_basis[0]
                             processed_col_values[k] = current_val_dec
                             distributed_sum_check = processed_col_values[k]
                         else:
                             for k in indices_with_valid_basis[:-1]:
                                 basis_val = basis_values_dec[k]
                                 proportion = basis_val / total_basis_in_block
                                 distributed_value = quantize_decimal(current_val_dec * proportion, places=col_places)
                                 processed_col_values[k] = distributed_value
                                 distributed_sum_check += distributed_value
                             
                             last_idx = indices_with_valid_basis[-1]
                             remainder = quantize_decimal(current_val_dec - distributed_sum_check, places=col_places)
                             processed_col_values[last_idx] = remainder
                             distributed_sum_check += processed_col_values[last_idx]

                         for k in block_indices:
                             if k not in indices_with_valid_basis:
                                 processed_col_values[k] = decimal.Decimal(0)

                         tolerance = dist_precision / decimal.Decimal(2)
                         diff = abs(distributed_sum_check - current_val_dec)
                         if not diff <= tolerance:
                               logging.warning(f"{log_row_context}: Distribution Check potentially FAILED for block. Diff: {diff:.10f}")

                    else:
                        for k in distribution_rows_indices:
                            if processed_col_values[k] is None:
                                processed_col_values[k] = decimal.Decimal(0)

                    i = j
                else:
                    i += 1

            else:
                if processed_col_values[i] is None:
                    processed_col_values[i] = decimal.Decimal(0)
                i += 1

        for idx, row in enumerate(processed_data):
             if processed_col_values[idx] is not None:
                  if col_name in row:
                       if f"{col_name}_raw" not in row or row.get(f"{col_name}_raw") is None:
                            row[f"{col_name}_raw"] = row[col_name]
                  row[col_name] = processed_col_values[idx]

    logging.info(f"{prefix} Value distribution processing COMPLETED for all requested columns.")
    return processed_data
