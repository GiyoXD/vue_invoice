import logging
from typing import List, Dict, Any, Optional
from openpyxl.utils import get_column_letter
from ..raw_row import RawInvoiceRow
from ..config import HEADER_SEARCH_COL_RANGE, HEADERLESS_COLUMN_PATTERNS
from .exceptions import DataValidationError
from .helpers import _find_first_data_row, _is_valid_cell_value

logger = logging.getLogger(__name__)

_STANDARD_REQUIRED_COLS = ('col_po', 'col_item', 'col_qty_pcs', 'col_net', 'col_gross', 'col_cbm')
_SUMMARY_REQUIRED_COLS = ('col_po', 'col_item', 'col_net')
_STRICT_ALL_ROWS_COLS = ('col_po', 'col_item', 'col_qty_pcs', 'col_qty_sf', 'col_unit_price', 'col_amount')
_PRICING_COLUMNS = ('col_amount', 'col_unit_price', 'col_qty_sf')


def _parse_float(value: Any) -> Optional[float]:
    """Parse a raw Excel cell value into a float, or return None if non-numeric."""
    if value is None:
        return None
    try:
        return float(str(value).replace(',', '').strip())
    except (ValueError, TypeError):
        return None


def validate_no_duplicate_amount_columns(
    sheet,
    header_row: int,
    column_mapping: Optional[Dict[str, str]] = None,
    alias_lookup: Optional[Dict[str, List[str]]] = None,
):
    """
    Scans the header row and raises DataValidationError if multiple columns
    are mapped to 'col_amount' (via header aliases or data pattern matching).
    """
    from ..sheet_parser import get_alias_lookup, _is_numeric, _matches_any_pattern

    active_alias_lookup = alias_lookup if alias_lookup is not None else get_alias_lookup()

    # Find the first row below header that actually has data
    data_row = _find_first_data_row(sheet, header_row)

    # Collect columns that have already been mapped to other headers (not col_amount)
    mapped_cols = set()
    if column_mapping:
        for canonical, col_letter in column_mapping.items():
            if canonical != 'col_amount' and col_letter:
                mapped_cols.add(col_letter.upper())

    amount_cols = []
    alias_matched_cols = []

    # 1. First pass: check explicit header text alias mapping
    for col_num in range(HEADER_SEARCH_COL_RANGE[0], HEADER_SEARCH_COL_RANGE[1] + 1):
        cell = sheet.cell(row=header_row, column=col_num)
        val = str(cell.value or '').strip().upper()
        if val:
            col_letter = get_column_letter(col_num)
            if col_letter.upper() not in mapped_cols:
                candidates = active_alias_lookup.get(val, [])
                if "col_amount" in candidates:
                    alias_matched_cols.append(col_num)
                    amount_cols.append(f"{col_letter} ('{cell.value or '<empty>'}')")

    # 2. Second pass: check unrecognized/unmapped columns using pattern + left adjacent cell < 2 heuristic
    has_explicit_amount = len(alias_matched_cols) > 0
    amount_patterns = HEADERLESS_COLUMN_PATTERNS.get("col_amount", [])
    for col_num in range(HEADER_SEARCH_COL_RANGE[0], HEADER_SEARCH_COL_RANGE[1] + 1):
        if col_num in alias_matched_cols:
            continue

        cell = sheet.cell(row=header_row, column=col_num)
        val = str(cell.value or '').strip().upper()

        # If we have an explicit alias match elsewhere, only perform the heuristic check
        # on truly headerless/empty columns. If no explicit alias match exists, we can
        # check any unrecognized column.
        if has_explicit_amount and val != "":
            continue

        col_letter = get_column_letter(col_num)
        if col_letter.upper() not in mapped_cols and amount_patterns:
            data_val = sheet.cell(row=data_row, column=col_num).value
            matches_pattern = _matches_any_pattern(data_val, amount_patterns)

            # Left adjacent cell heuristic check (value < 2)
            has_left_unit_price = False
            if col_num > 1:
                left_val = sheet.cell(row=data_row, column=col_num - 1).value
                left_num = _parse_float(left_val)
                if left_num is not None and 0 < left_num < 2 and _is_numeric(data_val):
                    has_left_unit_price = True

            if matches_pattern and has_left_unit_price:
                amount_cols.append(f"{col_letter} ('{cell.value or '<empty>'}')")

    if len(amount_cols) > 1:
        raise DataValidationError(
            f"Data Validation Error: Duplicate 'col_amount' columns detected on header row {header_row}: {', '.join(amount_cols)}. "
            f"Please ensure only one column is mapped to 'Amount'."
        )


def validate_col_level_discount(
    table_data: List[RawInvoiceRow],
    table_id_str: Optional[str] = None,
    monitor: Optional[Any] = None
) -> None:
    """
    Scans table_data for any rows where 'col_level' contains '折扣'.
    Logs a warning if discount rows are found.
    """
    if not table_data:
        return

    discount_rows = []
    for idx, row in enumerate(table_data):
        val = row.col_level
        if val is not None and '折扣' in val:
            discount_rows.append(row.row_num if row.row_num is not None else idx + 1)

    if discount_rows:
        row_list = ', '.join(str(r) for r in discount_rows)
        msg = f"[{table_id_str or 'Table'}] Warning: '折扣' (discount) detected in col_level on {len(discount_rows)} row(s): row(s) {row_list}."
        logger.warning(msg)
        if monitor:
            monitor.log_warning(msg)


check_discount_in_col_level = validate_col_level_discount


def validate_table_data_presence(
    current_table_data: List[RawInvoiceRow],
    table_id_str: str,
    column_mapping: Dict[str, str],
    monitor: Optional[Any] = None,
    parser_mode: str = "standard"
):
    """
    Validates that required columns exist in headers and contain valid values across rows.
    """
    validate_col_level_discount(current_table_data, table_id_str, monitor=monitor)

    always_required = _SUMMARY_REQUIRED_COLS if parser_mode == "summary" else _STANDARD_REQUIRED_COLS

    if not current_table_data:
        logger.warning(f"Validation: {table_id_str} has no data rows to validate.")
        return

    def _cell_val(row: RawInvoiceRow, col: str) -> Any:
        val = getattr(row, col)
        if col == "col_cbm" and val is None:
            return row.col_cbm_raw
        return val

    first_row = current_table_data[0]
    required_cols = list(always_required) + [c for c in _PRICING_COLUMNS if c in column_mapping]
    missing_data_cols = [f"{c} (Missing Header)" for c in required_cols if c not in column_mapping]

    for col in required_cols:
        if col in column_mapping:
            is_num = col not in ('col_po', 'col_item')
            if not _is_valid_cell_value(_cell_val(first_row, col), is_numeric=is_num):
                missing_data_cols.append(col)

    if missing_data_cols:
        row_num = first_row.row_num if first_row.row_num is not None else '?'
        err_msg = f"Row {row_num}: Missing columns: {', '.join(missing_data_cols)}"
        if monitor:
            monitor.log_process_item(f"{table_id_str} First-Row Validation", status="error", error=err_msg)
        raise DataValidationError(err_msg)

    # Validate all rows for critical identifiers, qty & pricing columns
    check_all_cols = [c for c in _STRICT_ALL_ROWS_COLS if c in column_mapping]

    for row in current_table_data:
        missing_in_row = [
            c for c in check_all_cols
            if not _is_valid_cell_value(_cell_val(row, c), is_numeric=(c not in ('col_po', 'col_item')))
        ]
        if missing_in_row:
            row_num = row.row_num if row.row_num is not None else '?'
            err_msg = f"Row {row_num}: Missing or zero value for: {', '.join(missing_in_row)}"
            if monitor:
                monitor.log_process_item(f"{table_id_str} Row Validation", status="error", error=err_msg)
            raise DataValidationError(err_msg)
