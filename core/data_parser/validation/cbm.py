import logging
import decimal
from typing import List, Dict, Any, Optional, Tuple, Union
from ..raw_row import RawInvoiceRow
from .exceptions import DataValidationError

logger = logging.getLogger(__name__)


def _resolve_basis_col(column_mapping: Optional[Dict[str, str]]) -> str:
    """Determine the basis column (prefer col_qty_pcs if mapped, else col_qty_sf)."""
    if column_mapping and 'col_qty_pcs' not in column_mapping and 'col_qty_sf' in column_mapping:
        return 'col_qty_sf'
    return 'col_qty_pcs'


def _get_basis_value(row: RawInvoiceRow, basis_col: str) -> Optional[Union[int, decimal.Decimal]]:
    """Return the typed basis column value for a row."""
    if basis_col == 'col_qty_sf':
        return row.col_qty_sf
    return row.col_qty_pcs


def _check_row_ratios(data_rows: List[RawInvoiceRow], basis_col: str) -> List[str]:
    """Check each row for zero CBM with positive basis, CBM without basis, or abnormally high ratio."""
    violations: List[str] = []
    for row in data_rows:
        basis_dec = _get_basis_value(row, basis_col)
        cbm_dec = row.col_cbm
        row_num = row.row_num if row.row_num is not None else '?'

        if basis_dec is None or basis_dec <= 0:
            if cbm_dec is not None and cbm_dec > 0:
                violations.append(
                    f"Row {row_num}: CBM ({cbm_dec:.4f}) present but missing or zero {basis_col}. Corrupted Excel data."
                )
            continue

        if cbm_dec is None or cbm_dec == 0:
            violations.append(
                f"Row {row_num}: Zero CBM ({basis_dec:.0f}pcs)"
            )
            continue

        ratio = cbm_dec / basis_dec
        if ratio > decimal.Decimal('0.5'):
            violations.append(
                f"Row {row_num}: High ratio ({ratio:.2f} > 0.5)"
            )
    return violations


def _check_po_monotonicity(data_rows: List[RawInvoiceRow], basis_col: str) -> List[str]:
    """Check monotonicity within each PO group (more pieces should not yield less CBM beyond tolerance)."""
    po_groups: Dict[str, List[Tuple[RawInvoiceRow, Union[int, decimal.Decimal], decimal.Decimal]]] = {}
    for row in data_rows:
        po_val = row.col_po
        if not po_val:
            continue
        po_str = po_val.strip()
        if not po_str:
            continue
        basis_dec = _get_basis_value(row, basis_col)
        if basis_dec is None or basis_dec <= 0:
            continue
        cbm_dec = row.col_cbm if row.col_cbm is not None else decimal.Decimal(0)
        po_groups.setdefault(po_str, []).append((row, basis_dec, cbm_dec))

    violations: List[str] = []
    tolerance = decimal.Decimal('0.0001')
    cbm_tol_pct = decimal.Decimal('0.032')  # 3.2% relative tolerance
    for group_rows in po_groups.values():
        if len(group_rows) < 2:
            continue

        sorted_group = sorted(group_rows, key=lambda x: x[1])
        for i in range(len(sorted_group) - 1):
            low_row, low_basis, low_cbm = sorted_group[i]
            high_row, high_basis, high_cbm = sorted_group[i + 1]

            if high_basis > low_basis:
                allowed_cbm = low_cbm * (decimal.Decimal('1.0') - cbm_tol_pct)
                if high_cbm < allowed_cbm - tolerance:
                    row_a = low_row.row_num
                    row_b = high_row.row_num
                    if row_a is not None and row_b is not None and row_a > row_b:
                        row_a, row_b = row_b, row_a
                    row_a_label = row_a if row_a is not None else '?'
                    row_b_label = row_b if row_b is not None else '?'
                    discrepancy = low_cbm - high_cbm
                    violations.append(
                        f"Row {row_a_label} & {row_b_label}: Qty/CBM wrong ({high_basis:.0f}pcs={high_cbm:.2f}, {low_basis:.0f}pcs={low_cbm:.2f}, discrepancy {discrepancy:.2f} CBM)"
                    )
    return violations


def _check_ratio_outliers(data_rows: List[RawInvoiceRow], basis_col: str) -> List[str]:
    """Detect rows whose CBM/basis ratio is >10x or <0.1x the table median (when >= 3 valid ratios)."""
    ratio_entries: List[Tuple[RawInvoiceRow, decimal.Decimal]] = []
    for row in data_rows:
        basis_dec = _get_basis_value(row, basis_col)
        cbm_dec = row.col_cbm
        if basis_dec is None or basis_dec <= 0 or cbm_dec is None or cbm_dec <= 0:
            continue
        ratio_entries.append((row, cbm_dec / basis_dec))

    if len(ratio_entries) < 3:
        return []

    sorted_ratios = sorted(ratio for _, ratio in ratio_entries)
    n = len(sorted_ratios)
    if n % 2 == 1:
        median_ratio = sorted_ratios[n // 2]
    else:
        median_ratio = (sorted_ratios[n // 2 - 1] + sorted_ratios[n // 2]) / decimal.Decimal(2)

    upper_limit = median_ratio * decimal.Decimal(10)
    lower_limit = median_ratio * decimal.Decimal('0.1')

    violations: List[str] = []
    for row, ratio in ratio_entries:
        if ratio > upper_limit or ratio < lower_limit:
            row_num = row.row_num if row.row_num is not None else '?'
            violations.append(
                f"Row {row_num}: Outlier ({ratio:.2f} vs median {median_ratio:.2f})"
            )
    return violations


def validate_cbm_pcs_proportion(
    data_rows: List[RawInvoiceRow],
    table_id_str: str,
    column_mapping: Dict[str, str],
    monitor: Optional[Any] = None,
    ignore_cbm_warning: bool = False
):
    """
    Validates CBM and PCS (or other basis column) proportions to detect:
    - Zero CBM when basis (PCS/SF) > 0.
    - Abnormally high ratio (> 0.5 CBM/unit).
    - Monotonicity violations within each PO (A having more pieces than B, but A having less CBM).
    - Ratio outliers (> 10x or < 0.1x of the median ratio across the table, if >= 3 rows have valid ratios).
    """
    prefix = "[validate_cbm_pcs_proportion]"
    col_cbm = 'col_cbm'
    basis_col = _resolve_basis_col(column_mapping)

    if col_cbm not in column_mapping:
        logger.debug(f"{prefix} CBM column ({col_cbm}) not in column_mapping, skipping CBM validation.")
        return
    if basis_col not in column_mapping:
        logger.debug(f"{prefix} Basis column ({basis_col}) not in column_mapping, skipping CBM validation.")
        return

    # Skip if the table contains no non-zero CBM values
    if not any(row.col_cbm is not None and row.col_cbm > 0 for row in data_rows):
        logger.debug(f"{prefix} Table has no positive CBM values, skipping proportion validation.")
        return

    violations = [
        *_check_row_ratios(data_rows, basis_col),
        *_check_po_monotonicity(data_rows, basis_col),
        *_check_ratio_outliers(data_rows, basis_col),
    ]

    if violations:
        summary = "CBM Errors:\n" + "\n".join(violations)

        if ignore_cbm_warning:
            logger.warning(f"[{table_id_str}] [CBM Validation Bypassed]: {summary}")
            if monitor:
                table_prefix = f"[{table_id_str}] " if table_id_str else ""
                monitor.log_warning(f"{table_prefix}Ignored CBM Warnings: {summary}")
        else:
            if monitor:
                monitor.log_process_item(f"{table_id_str} CBM Validation", status="error", error=summary)
            raise DataValidationError(summary)


def validate_distribution_basis(
    data_rows: List[RawInvoiceRow],
    table_id_str: Optional[str] = None,
    column_mapping: Optional[Dict[str, str]] = None,
    monitor: Optional[Any] = None,
    ignore_cbm_warning: bool = False
) -> None:
    """
    Validates that rows with distributable metrics (CBM) have a valid positive basis (e.g. PCS or SF).
    Raises DataValidationError if a row has CBM but missing/zero basis.
    """
    prefix = f"[validate_distribution_basis{f' in {table_id_str}' if table_id_str else ''}]"
    basis_col = _resolve_basis_col(column_mapping)

    if not any(row.col_cbm is not None for row in data_rows):
        return

    for idx, row in enumerate(data_rows):
        cbm_dec = row.col_cbm
        if cbm_dec is not None and cbm_dec > 0:
            basis_dec = _get_basis_value(row, basis_col)
            if basis_dec is None or basis_dec <= 0:
                row_num = row.row_num if row.row_num is not None else idx + 1
                err_msg = f"Row {row_num}: Has CBM ({cbm_dec:.4f}) but missing or zero {basis_col}. Corrupted Excel data."
                if ignore_cbm_warning:
                    logger.warning(f"{prefix} [Ignored]: {err_msg}")
                    if monitor:
                        monitor.log_warning(err_msg)
                else:
                    logger.error(f"{prefix} {err_msg}")
                    if monitor:
                        monitor.log_process_item(f"{table_id_str or 'Table'} Basis Validation", status="error", error=err_msg)
                    raise DataValidationError(err_msg)

