import logging
import decimal
import re
from typing import List, Any, Optional
from ..raw_row import RawInvoiceRow
from .exceptions import DataValidationError

logger = logging.getLogger(__name__)

_PALLET_NO_PATTERNS = (
    re.compile(r'^([+-]?\d+(?:\.\d+)?)$', re.IGNORECASE),
    re.compile(r'^([+-]?\d+(?:\.\d+)?)\s*(?:[-~–—/]|to\b|of\b|至|到)', re.IGNORECASE),
    re.compile(r'^([+-]?\d+(?:\.\d+)?)\s*(?:plt|pallet|托|箱|件|ctn)?$', re.IGNORECASE),
)


def _normalize_pallet_id(raw_id: Optional[str]) -> str:
    """Normalize pallet ID to stripped uppercase string."""
    if raw_id is None:
        return ""
    return raw_id.strip().upper()


def _parse_pallet_no_marker(raw_no: str) -> int:
    """Parse an un-normalized col_pallet_no string into a binary marker (1 or 0)."""
    val_str = raw_no.strip()
    if not val_str:
        return 0
    cleaned = val_str.replace(',', '')
    for pattern in _PALLET_NO_PATTERNS:
        match = pattern.match(cleaned)
        if match:
            return 1 if decimal.Decimal(match.group(1)) >= 1 else 0
    return 0


def _row_pallet_marker(row: RawInvoiceRow) -> int:
    """Return binary pallet marker (1 or 0) from typed col_pallet_count, falling back to col_pallet_no."""
    if row.col_pallet_count is not None:
        return 1 if row.col_pallet_count >= 1 else 0
    if row.col_pallet_no is not None:
        return _parse_pallet_no_marker(row.col_pallet_no)
    return 0


def _check_pallet_pairing(
    table_data: List[RawInvoiceRow],
    has_id: bool,
    table_id_str: Optional[str],
    monitor: Optional[Any],
) -> None:
    """Phase 1: Ensure every row with sqft data has a pallet ID when the column exists."""
    if has_id:
        missing_id_rows = []
        for idx, row in enumerate(table_data):
            row_num = row.row_num if row.row_num is not None else idx + 1
            sqft_val = row.col_qty_sf
            pallet_id = _normalize_pallet_id(row.col_pallet_id)

            has_sqft = sqft_val is not None and sqft_val != 0
            if has_sqft and not pallet_id:
                missing_id_rows.append(row_num)

        if missing_id_rows:
            row_list = ', '.join(str(r) for r in missing_id_rows[:10])
            suffix = f" (and {len(missing_id_rows) - 10} more)" if len(missing_id_rows) > 10 else ""
            msg = (
                f"[{table_id_str or 'Table'}] [Pallet Pairing] {len(missing_id_rows)} row(s) have sqft data but missing Pallet ID: "
                f"rows {row_list}{suffix}. Operator may have forgotten to fill these."
            )
            logger.warning(msg)
            if monitor:
                monitor.log_warning(msg)
    else:
        msg = f"[Pallet Pairing] col_pallet_id column not found in {table_id_str or 'data'}. Skipping pallet ID validation."
        logger.warning(msg)
        if monitor:
            monitor.log_warning(msg)


def _check_pallet_correlation(table_data: List[RawInvoiceRow]) -> None:
    """Phase 2: Verify col_pallet_count transitions align with col_pallet_id continuity."""
    last_pallet_id = None
    seen_pallet_ids = set()

    for idx, row in enumerate(table_data):
        row_num = row.row_num if row.row_num is not None else idx + 1
        raw_count = row.col_pallet_count if row.col_pallet_count is not None else row.col_pallet_no
        count = _row_pallet_marker(row)
        pallet_id = _normalize_pallet_id(row.col_pallet_id)

        if not pallet_id and count == 0:
            continue

        if count == 1 and not pallet_id:
            raise DataValidationError(
                f"Row {row_num}: Pallet ID missing (count = 1)"
            )

        if pallet_id != last_pallet_id:
            if count != 1:
                raise DataValidationError(
                    f"Row {row_num}: Pallet ID changed to '{pallet_id}' but count is {raw_count}"
                )

            if pallet_id in seen_pallet_ids:
                raise DataValidationError(
                    f"Row {row_num}: Pallet ID '{pallet_id}' reappeared after gap"
                )
            seen_pallet_ids.add(pallet_id)
        else:
            if count != 0:
                raise DataValidationError(
                    f"Row {row_num}: Pallet count is 1 but Pallet ID did not change ('{pallet_id}')"
                )

        last_pallet_id = pallet_id


def _check_pallet_metric_alignment(
    table_data: List[RawInvoiceRow],
    has_id: bool,
    table_id_str: Optional[str],
    monitor: Optional[Any],
) -> None:
    """Phase 3: Warn when CBM or weight metrics appear on sub-rows (Pallet=0)."""
    for idx, row in enumerate(table_data):
        row_num = row.row_num if row.row_num is not None else idx + 1
        count = _row_pallet_marker(row)

        pallet_id = _normalize_pallet_id(row.col_pallet_id)
        pallet_label = f" (Pallet '{pallet_id}')" if pallet_id else ""

        if count == 0 and (not has_id or pallet_id):
            metrics = (
                ('CBM', row.col_cbm),
                ('Net Weight', row.col_net),
                ('Gross Weight', row.col_gross),
            )
            for metric_name, val in metrics:
                if val is not None and val != 0:
                    msg = (
                        f"[{table_id_str or 'Table'}] Row {row_num}{pallet_label}: "
                        f"{metric_name} ({val}) is on a sub-row (Pallet=0). Should be on main pallet row (Pallet=1)."
                    )
                    logger.warning(msg)
                    if monitor:
                        monitor.log_warning(msg)


def verify_pallet_integrity(
    table_data: List[RawInvoiceRow],
    table_id_str: Optional[str] = None,
    monitor: Optional[Any] = None
) -> None:
    """
    Validates pallet data integrity in three phases:
    
    Phase 1 — Pairing check (col_pallet_id vs col_qty_sf):
      If col_pallet_id column exists, every row with sqft data MUST have a pallet ID.
      Missing pallet ID on a data row = WARNING (operator forgot to fill it).
      If col_pallet_id column doesn't exist at all = warn and skip.
    
    Phase 2 — Correlation check (col_pallet_count vs col_pallet_id):
      Only runs if BOTH columns exist.
      - If col_pallet_id changed from last row, col_pallet_count MUST be 1.
      - If col_pallet_id is same as last row, col_pallet_count MUST be 0.
      - If col_pallet_count is 1, a valid non-empty col_pallet_id MUST be present.
      - A col_pallet_id cannot reappear after a different one (no gaps).

    Phase 3 — Pallet Metric Alignment Check (col_cbm, col_net, col_gross):
      Checks col_cbm, col_net, and col_gross alignment with pallet anchor rows.
      When count == 0 (sub-row) and the row has non-empty/non-zero value for any of
      ['col_cbm', 'col_net', 'col_gross'], logs a warning.
    """
    has_count = any(
        row.col_pallet_count is not None or row.col_pallet_no is not None
        for row in table_data
    )
    has_id = any(row.col_pallet_id is not None for row in table_data)

    if not has_id and not has_count:
        return

    _check_pallet_pairing(table_data, has_id, table_id_str, monitor)
    if has_id and has_count:
        _check_pallet_correlation(table_data)
    if has_count:
        _check_pallet_metric_alignment(table_data, has_id, table_id_str, monitor)
