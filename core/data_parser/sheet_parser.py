from datetime import date, datetime
from decimal import Decimal
import logging
import math
import re
from typing import Any, Dict, List, Optional, Tuple, Union
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from core.models.invoice_row import DECIMAL_FIELDS
from . import data_processor
from .data_processor.cbm import parse_cbm_formula
from .raw_row import RawInvoiceRow
from .validation.exceptions import DataValidationError

# --- Loop Profiler (non-invasive measurement) ---
from core.utils.loop_profiler import loop_profiler, tick

# Import config values, now including the new pattern-matching configs
from .config import (
    HEADER_SEARCH_ROW_RANGE,
    HEADER_SEARCH_COL_RANGE,
    STOP_EXTRACTION_ON_EMPTY_COLUMN,
    MAX_DATA_ROWS_TO_SCAN,
    DISTRIBUTION_BASIS_COLUMN,
    COLUMNS_TO_DISTRIBUTE,
    # --- Dependencies for the new smart function ---
    EXPECTED_HEADER_DATA_TYPES,
    EXPECTED_HEADER_PATTERNS,
    HEADERLESS_COLUMN_PATTERNS,
    EXPECTED_HEADER_VALUES,
    build_target_headers_map,
    load_target_headers_map,
)

logger = logging.getLogger(__name__)

_TOTAL_KEYWORDS = frozenset({"合计", "总计", "小计", "GRANDTOTAL", "TOTAL", "SUBTOTAL"})
_UNIT_PRICE_KEYWORDS = ("PRICE", "RATE", "单价")
_AMOUNT_KEYWORDS = ("AMOUNT", "VALUE", "TOTAL", "金额", "总价")


def build_alias_lookup(target_headers_map: Dict[str, List[str]]) -> Dict[str, List[str]]:
    """Build {ALIAS_UPPER: [canonical_name, ...]} from a target headers map."""
    lookup: Dict[str, List[str]] = {}
    for canonical, aliases in target_headers_map.items():
        for alias in aliases:
            key = str(alias).upper()
            if key not in lookup:
                lookup[key] = []
            lookup[key].append(canonical)
    return lookup


def get_alias_lookup(mapping_config: Optional[Dict[str, Any]] = None) -> Dict[str, List[str]]:
    """Build reverse alias lookup fresh from mapping_config or the DB mapping cache."""
    target_map = (
        build_target_headers_map(mapping_config)
        if mapping_config is not None
        else load_target_headers_map()
    )
    return build_alias_lookup(target_map)


# --- NEW: Helper functions for smart validation ---

def _is_numeric(value: Any) -> bool:
    """Helper to check if a value is a number or numeric string."""
    if value is None:
        return False
    if isinstance(value, (int, float, Decimal)):
        return True
    try:
        float(str(value).replace(',', '').strip())
        return True
    except (ValueError, TypeError):
        return False

def _is_string_like(value: Any) -> bool:
    """Helper to check if a value is a non-empty string or a number."""
    if value is None:
        return False
    if isinstance(value, str) and value.strip():
        return True
    if _is_numeric(value):
        return True
    return False

def _matches_any_pattern(value: Any, patterns: Union[str, List[str]]) -> bool:
    """
    Helper to check if a value's string representation matches ANY of the regex patterns in a list.
    """
    if value is None:
        return False

    value_strs = [str(value).strip()]
    try:
        # Only format as 2-decimal string if it is an int/float/Decimal or contains '.'
        # to avoid treating strings that are not numeric as floats matching amount format.
        if isinstance(value, (int, float, Decimal)) or '.' in str(value):
            clean_str = str(value).replace(',', '').strip()
            if re.match(r'^-?\d+(\.\d+)?$', clean_str):
                num_val = float(clean_str)
                value_strs.append(f"{num_val:.2f}")
    except (ValueError, TypeError):
        pass

    if not any(value_strs):
        return False

    # Ensure patterns is always a list for iteration
    if isinstance(patterns, str):
        patterns_list = [patterns]
    else:
        patterns_list = patterns

    # Check against each pattern in the list
    for pattern in patterns_list:
        for val_str in value_strs:
            try:
                if re.match(pattern, val_str, re.IGNORECASE):
                    # If any pattern matches, we return True immediately
                    return True
            except re.error as e:
                logger.error(f"[Pattern Check] Invalid regex pattern provided in config '{pattern}': {e}")
                continue # Try the next pattern
                
    # If no patterns matched after checking all of them
    return False


# --- SMART HEADER DETECTION (3-function decomposition) ---

def _score_cell(canonical_name: str, data_value: Any, row_num: int, col_num: int, parser_mode: str = "standard") -> Optional[int]:
    """
    Score a single cell's data value against a candidate canonical column name.
    
    Returns:
        int score (>0 if valid candidate), or None if hard-rejected.
        - 25: Exact value match (e.g. pallet_count == 1)
        - 15: Regex pattern match (e.g. CBM matches L*W*H)
        -  5: Type match (numeric/string as expected)
        -  4: Headerless pattern match (e.g. empty header but data looks like CBM)
        -  1: Mercy rule (empty data or fallback string)
        - None: Hard reject (pattern defined but data failed)
    """
    score = 0
    used_strict_value_check = False

    # Summary Mode Overrides for CBM (numeric) and pallet count (> 0)
    if parser_mode == "summary":
        if canonical_name == "col_cbm" and _is_numeric(data_value):
            score = 15
        elif canonical_name == "col_pallet_count" and _is_numeric(data_value):
            try:
                if float(str(data_value).replace(',', '').strip()) > 0:
                    score = 25
            except (ValueError, TypeError):
                pass
        if score > 0:
            return score

    # Priority 1: Exact value check (e.g. col_pallet_count must be 1)
    allowed_values = EXPECTED_HEADER_VALUES.get(canonical_name) if parser_mode != "summary" else None
    if allowed_values is not None:
        used_strict_value_check = True
        processed_data_value = int(data_value) if isinstance(data_value, str) and data_value.isdigit() else data_value
        if processed_data_value in allowed_values:
            score = 25

    # Priority 2: Pattern or type check
    if not used_strict_value_check:
        patterns_to_check = EXPECTED_HEADER_PATTERNS.get(canonical_name)
        if parser_mode == "summary" and canonical_name in ("col_cbm", "col_pallet_count"):
            patterns_to_check = None
        if patterns_to_check:
            if _matches_any_pattern(data_value, patterns_to_check):
                score = 15
            elif data_value is None or (isinstance(data_value, str) and not data_value.strip()):
                score = 1
            else:
                # Pattern was defined but data FAILED — hard reject.
                logger.debug(
                    f"[score_cell] Row {row_num} Col {col_num}: '{canonical_name}' "
                    f"pattern check FAILED for data '{data_value}'. Hard reject."
                )
                return None
        else:
            allowed_types = EXPECTED_HEADER_DATA_TYPES.get(canonical_name, ['string', 'numeric'])
            if ('numeric' in allowed_types and _is_numeric(data_value)) or \
               ('string' in allowed_types and _is_string_like(data_value)):
                score = 5

    # Priority 3: Mercy rule — don't let empty cells kill valid header matches
    if score == 0:
        if data_value is None or (isinstance(data_value, str) and not data_value.strip()):
            score = 1
        elif not used_strict_value_check:
            allowed_types = EXPECTED_HEADER_DATA_TYPES.get(canonical_name, ['string', 'numeric'])
            if 'string' in allowed_types:
                score = 1

    return score


def _score_row_candidates(
    sheet: Worksheet,
    row_num: int,
    parser_mode: str = "standard",
    alias_lookup: Optional[Dict[str, List[str]]] = None,
) -> Tuple[Dict[int, List[Dict[str, Any]]], set[int]]:
    """Scan all columns in row_num and score candidate canonical mappings."""
    active_alias_lookup = alias_lookup if alias_lookup is not None else get_alias_lookup()
    all_column_candidates: Dict[int, List[Dict[str, Any]]] = {}
    header_text_columns: set[int] = set()

    for col_num in range(HEADER_SEARCH_COL_RANGE[0], HEADER_SEARCH_COL_RANGE[1] + 1):
        header_cell = sheet.cell(row=row_num, column=col_num)
        header_value = str(header_cell.value or '').strip().upper()
        data_value = sheet.cell(row=row_num + 1, column=col_num).value

        col_scores: List[Dict[str, Any]] = []

        if header_value:
            candidate_canonicals = active_alias_lookup.get(header_value, [])
            tick("_process_row", sub="alias_lookups")
            for canonical_name in candidate_canonicals:
                score = _score_cell(canonical_name, data_value, row_num, col_num, parser_mode=parser_mode)
                if score is not None and score > 0:
                    col_scores.append({'score': score, 'name': canonical_name})
                    header_text_columns.add(col_num)

        # ALWAYS check strong data patterns (formerly just headerless), even if there's a header.
        # This prevents generic headers (like "PO" -> col_po) from stealing TTX PO data (25xxxxxx).
        # We skip col_amount from smart header matching based on data patterns alone to avoid false positives.
        for canonical_name, patterns in HEADERLESS_COLUMN_PATTERNS.items():
            if canonical_name == 'col_amount':
                continue
            if _matches_any_pattern(data_value, patterns):
                existing = next((c for c in col_scores if c['name'] == canonical_name), None)
                if existing:
                    existing['score'] = max(existing['score'], 15)
                else:
                    col_scores.append({'score': 16, 'name': canonical_name})

        if col_scores:
            all_column_candidates[col_num] = col_scores

    return all_column_candidates, header_text_columns


def _assign_price_and_amount_columns(
    sheet: Worksheet,
    row_num: int,
    alias_lookup: Optional[Dict[str, List[str]]] = None,
) -> Tuple[Optional[int], Optional[int]]:
    """Identify a unique adjacent or near-adjacent (col_unit_price, col_amount) pair."""
    active_alias_lookup = alias_lookup if alias_lookup is not None else get_alias_lookup()
    unit_col: Optional[int] = None
    amt_col: Optional[int] = None

    for col_num in range(HEADER_SEARCH_COL_RANGE[0], HEADER_SEARCH_COL_RANGE[1]):
        for offset in (1, 2):
            c1 = col_num
            c2 = col_num + offset
            if c2 > HEADER_SEARCH_COL_RANGE[1]:
                continue

            h1 = str(sheet.cell(row=row_num, column=c1).value or '').strip().upper()
            h2 = str(sheet.cell(row=row_num, column=c2).value or '').strip().upper()
            d1 = sheet.cell(row=row_num + 1, column=c1).value
            d2 = sheet.cell(row=row_num + 1, column=c2).value

            if not (h1 and h2 and _is_numeric(d1) and _is_numeric(d2)):
                continue

            c1_is_unit = any(kw in h1 for kw in _UNIT_PRICE_KEYWORDS) or "col_unit_price" in active_alias_lookup.get(h1, []) or h1 == "USD"
            c2_is_amt = any(kw in h2 for kw in _AMOUNT_KEYWORDS) or "col_amount" in active_alias_lookup.get(h2, []) or h2 == "USD"

            if not (c1_is_unit and c2_is_amt):
                continue

            c1_is_amt_only = any(kw in h1 for kw in _AMOUNT_KEYWORDS) and not any(kw in h1 for kw in _UNIT_PRICE_KEYWORDS)
            c2_is_unit_only = any(kw in h2 for kw in _UNIT_PRICE_KEYWORDS) and not any(kw in h2 for kw in _AMOUNT_KEYWORDS)
            if c1_is_amt_only or c2_is_unit_only:
                continue

            if unit_col is None and amt_col is None:
                unit_col = c1
                amt_col = c2
            elif unit_col != c1 or amt_col != c2:
                raise DataValidationError(
                    f"Data Validation Error: Multiple unit price and amount column pairs detected: "
                    f"{get_column_letter(unit_col)}/{get_column_letter(amt_col)} and {get_column_letter(c1)}/{get_column_letter(c2)}."
                )

    return unit_col, amt_col


def _assign_greedy_columns(
    sheet: Worksheet,
    row_num: int,
    all_column_candidates: Dict[int, List[Dict[str, Any]]],
    header_text_columns: set[int],
    potential_mapping: Dict[str, str],
    processed_canonicals: set[str],
) -> Tuple[int, int]:
    """Greedily assign remaining candidate columns by descending score."""
    added_score = 0
    header_text_match_count = 0
    flat_candidates = [
        {'score': c['score'], 'col_num': col_num, 'name': c['name']}
        for col_num, candidates in all_column_candidates.items()
        for c in candidates
    ]
    flat_candidates.sort(key=lambda x: x['score'], reverse=True)

    mapped_physical_cols: set[int] = set()
    for item in flat_candidates:
        col_num = item['col_num']
        canonical_name = item['name']
        score = item['score']

        # If we have already resolved the canonical name (e.g. col_unit_price/col_amount) via tie-breaker,
        # but another column matches it, raise a duplicate validation error.
        if canonical_name in processed_canonicals and canonical_name in ('col_unit_price', 'col_amount'):
            current_mapped_col = potential_mapping.get(canonical_name)
            if current_mapped_col and current_mapped_col != get_column_letter(col_num):
                cell = sheet.cell(row=row_num, column=col_num)
                if cell.value is not None and str(cell.value).strip():
                    raise DataValidationError(
                        f"Data Validation Error: Duplicate mapping detected. Column {get_column_letter(col_num)} "
                        f"('{cell.value}') matches '{canonical_name}', which was already mapped to Column {current_mapped_col}."
                    )

        if col_num not in mapped_physical_cols and canonical_name not in processed_canonicals:
            potential_mapping[canonical_name] = get_column_letter(col_num)
            processed_canonicals.add(canonical_name)
            mapped_physical_cols.add(col_num)
            added_score += score
            if col_num in header_text_columns:
                header_text_match_count += 1

    return added_score, header_text_match_count


@loop_profiler.watch("_process_row")
def _process_row(
    sheet: Worksheet,
    row_num: int,
    parser_mode: str = "standard",
    alias_lookup: Optional[Dict[str, List[str]]] = None,
) -> Tuple[Dict[str, str], int, int]:
    """
    Process a single row: scan all columns, score candidates, resolve ties.
    
    Returns:
        Tuple of (column_mapping dict, total_row_score, header_text_match_count).
        column_mapping: {canonical_name: column_letter, ...}
        header_text_match_count: number of columns matched via actual header text (not data-pattern-only)
    """
    active_alias_lookup = alias_lookup if alias_lookup is not None else get_alias_lookup()
    all_column_candidates, header_text_columns = _score_row_candidates(
        sheet,
        row_num,
        parser_mode=parser_mode,
        alias_lookup=active_alias_lookup,
    )

    potential_mapping: Dict[str, str] = {}
    current_row_score = 0
    processed_canonicals: set[str] = set()

    unit_col, amt_col = _assign_price_and_amount_columns(
        sheet,
        row_num,
        alias_lookup=active_alias_lookup,
    )
    if unit_col is not None and amt_col is not None:
        potential_mapping['col_unit_price'] = get_column_letter(unit_col)
        potential_mapping['col_amount'] = get_column_letter(amt_col)
        processed_canonicals.update(('col_unit_price', 'col_amount'))
        current_row_score += 10  # Bonus for resolving tie
        all_column_candidates.pop(unit_col, None)
        all_column_candidates.pop(amt_col, None)

    greedy_score, header_text_match_count = _assign_greedy_columns(
        sheet,
        row_num,
        all_column_candidates,
        header_text_columns,
        potential_mapping,
        processed_canonicals,
    )
    current_row_score += greedy_score

    return potential_mapping, current_row_score, header_text_match_count


@loop_profiler.watch("find_and_map_smart_headers")
def find_and_map_smart_headers(sheet: Worksheet, parser_mode: str = "standard") -> Optional[Tuple[int, Dict[str, str]]]:
    """
    Finds and maps headers using a scoring system. Evaluates all rows in the
    search range and selects the one with the highest cumulative score.
    
    Delegates to:
        - _score_cell(): Scores a single canonical candidate against cell data.
        - _process_row(): Scans all columns in a row, resolves ties, returns mapping.
    
    Returns:
        Tuple of (header_row_number, column_mapping) or None if no valid row found.
    """
    best_result: Optional[Tuple[int, Dict[str, str]]] = None
    highest_row_score = 0
    alias_lookup = get_alias_lookup()

    for row_num in range(HEADER_SEARCH_ROW_RANGE[0], HEADER_SEARCH_ROW_RANGE[1] + 1):
        if row_num + 1 > sheet.max_row:
            continue

        tick("find_and_map_smart_headers", sub="rows_scanned")
        potential_mapping, current_row_score, _ = _process_row(
            sheet,
            row_num,
            parser_mode=parser_mode,
            alias_lookup=alias_lookup,
        )

        if len(potential_mapping) >= 3 and current_row_score > highest_row_score:
            highest_row_score = current_row_score
            best_result = (row_num, potential_mapping)

    if best_result:
        logger.info(f"[find_and_map_smart_headers] Header row confirmed at {best_result[0]} (score {highest_row_score})")
        
        # --- VALIDATE DUPLICATE COL_AMOUNT ---
        from .validation.presence import validate_no_duplicate_amount_columns
        validate_no_duplicate_amount_columns(sheet, best_result[0], best_result[1], alias_lookup=alias_lookup)
        
        return best_result

    logger.error("[find_and_map_smart_headers] FAILED: No row passed smart validation.")
    return None


_BLANK_STR_TOKENS = frozenset({"nan", "none", "inf", "-inf", "+inf", "infinity", "-infinity", "+infinity"})
_BLANK_NUM_TOKENS = _BLANK_STR_TOKENS | {"-", "n/a"}
_INT_FIELDS = frozenset({"col_qty_pcs", "col_pallet_count", "col_qty_header", "row_num"})
_DATE_FIELDS = frozenset({"col_inv_date", "col_production_date", "col_date_recipt"})
_CBM_FORMULA_RE = re.compile(r"[*xX]")


def _is_nonfinite(val: float | Decimal) -> bool:
    if isinstance(val, Decimal):
        return val.is_nan() or val.is_infinite()
    return math.isnan(val) or math.isinf(val)


def _clean_excel_str(val: Any) -> Optional[str]:
    if val is None:
        return None
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, float):
        if _is_nonfinite(val):
            return None
        return str(int(val)) if val.is_integer() else str(val)
    if isinstance(val, Decimal):
        if _is_nonfinite(val):
            return None
        return str(int(val)) if val == val.to_integral_value() else str(val)
    s = str(val).strip()
    return None if (not s or s.lower() in _BLANK_STR_TOKENS) else s


def _clean_excel_decimal(val: Any) -> Optional[Decimal]:
    if val is None:
        return None
    if isinstance(val, bool):
        raise ValueError("Boolean is not a valid Decimal")
    if isinstance(val, Decimal):
        return None if _is_nonfinite(val) else val
    if isinstance(val, float):
        return None if _is_nonfinite(val) else Decimal(str(val))
    if isinstance(val, int):
        return Decimal(val)
    if isinstance(val, str):
        s = val.strip().lstrip("=").strip().replace(",", "").replace("$", "")
        if not s or s.lower() in _BLANK_NUM_TOKENS:
            return None
        d = Decimal(s)
        return None if _is_nonfinite(d) else d
    raise ValueError(f"Cannot convert {type(val).__name__} to Decimal")


def _clean_excel_int(val: Any) -> Optional[int]:
    if val is None:
        return None
    if isinstance(val, bool):
        raise ValueError("Boolean is not a valid int")
    if isinstance(val, int):
        return val
    if isinstance(val, (float, Decimal)):
        if _is_nonfinite(val):
            return None
        integral = val.is_integer() if isinstance(val, float) else val == val.to_integral_value()
        if not integral:
            raise ValueError(f"Expected integer value, got {val!r}")
        return int(val)
    if isinstance(val, str):
        s = val.strip().replace(",", "")
        if not s or s.lower() in _BLANK_NUM_TOKENS:
            return None
        d = Decimal(s)
        if _is_nonfinite(d):
            return None
        if d != d.to_integral_value():
            raise ValueError(f"Expected integer value, got {val!r}")
        return int(d)
    raise ValueError(f"Cannot convert {type(val).__name__} to int")


def _clean_excel_date(val: Any) -> Optional[date | str]:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    return _clean_excel_str(val)


def _clean_cell_for_field(canonical_name: str, cell_value: Any) -> Any:
    if canonical_name in DECIMAL_FIELDS:
        return _clean_excel_decimal(cell_value)
    if canonical_name in _INT_FIELDS:
        return _clean_excel_int(cell_value)
    if canonical_name in _DATE_FIELDS:
        return _clean_excel_date(cell_value)
    return _clean_excel_str(cell_value)


def _is_total_row(sheet: Worksheet, row_num: int, column_mapping: Dict[str, str]) -> bool:
    """Return True if row_num looks like a summary/total row rather than a data row."""
    max_col = min(HEADER_SEARCH_COL_RANGE[1] + 1, (sheet.max_column or 30) + 1)
    po_col = column_mapping.get('col_po')
    for col_idx in range(HEADER_SEARCH_COL_RANGE[0], max_col):
        c_val = sheet.cell(row=row_num, column=col_idx).value
        if isinstance(c_val, str):
            c_clean = re.sub(r'[\s_]+', '', c_val).upper()
            if c_clean in _TOTAL_KEYWORDS:
                po_val = sheet[f"{po_col}{row_num}"].value if po_col else None
                po_clean = re.sub(r'[\s_]+', '', str(po_val or '')).upper()
                if not po_val or po_clean in _TOTAL_KEYWORDS:
                    return True
    return False


def _extract_row(
    sheet: Worksheet,
    row_num: int,
    col_letter_to_canonical: Dict[str, str],
    parser_mode: str,
) -> Optional[RawInvoiceRow]:
    """Extract and validate a single worksheet row into a RawInvoiceRow, or None if empty."""
    row_dict: Dict[str, Any] = {}

    for col_letter, canonical_name in col_letter_to_canonical.items():
        cell_value = sheet[f"{col_letter}{row_num}"].value
        if canonical_name == "col_cbm":
            raw_cbm = _clean_excel_str(cell_value)
            if raw_cbm is not None:
                row_dict["col_cbm_raw"] = raw_cbm
            if isinstance(cell_value, str) and _CBM_FORMULA_RE.search(cell_value):
                cbm_val, cleaned_formula = parse_cbm_formula(cell_value)
                row_dict["col_cbm"] = cbm_val
                if cleaned_formula is not None:
                    row_dict["col_cbm_raw"] = cleaned_formula
            else:
                row_dict["col_cbm"] = _clean_excel_decimal(cell_value)
            continue

        if canonical_name == "col_pallet_count" and parser_mode != "summary":
            if isinstance(cell_value, str) and not cell_value.strip().lstrip("+-").replace(",", "").replace(".", "", 1).isdigit():
                raw_pallet = _clean_excel_str(cell_value)
                if raw_pallet is not None and "col_pallet_no" not in row_dict:
                    row_dict["col_pallet_no"] = raw_pallet
                row_dict["col_pallet_count"] = None
            else:
                row_dict["col_pallet_count"] = _clean_excel_int(cell_value)
            continue

        row_dict[canonical_name] = _clean_cell_for_field(canonical_name, cell_value)

    if any(v is not None and (not isinstance(v, str) or v.strip() != "") for v in row_dict.values()):
        row_dict["_row_num"] = row_num
        return RawInvoiceRow.model_validate(row_dict)
    return None


@loop_profiler.watch("extract_multiple_tables")
def extract_multiple_tables(sheet: Worksheet, header_rows: List[int], column_mapping: Dict[str, str], parser_mode: str = "standard") -> List[List[RawInvoiceRow]]:
    """
    Extracts data for multiple tables defined by header_rows using the validated column_mapping.
    Returns a list of tables, each a list of validated RawInvoiceRow objects.
    """
    if not header_rows or not column_mapping:
        logger.warning("[extract_multiple_tables] No header rows or column mapping provided.")
        return []

    all_tables_data: List[List[RawInvoiceRow]] = []
    stop_col_letter = column_mapping.get(STOP_EXTRACTION_ON_EMPTY_COLUMN)
    prefix = "[extract_multiple_tables]"

    logger.debug(f"{prefix} Starting extraction for {len(header_rows)} tables: {header_rows} (Row List Format)")

    for i, header_row in enumerate(header_rows):
        table_index = i + 1
        start_data_row = header_row + 1
        
        if i + 1 < len(header_rows):
            max_possible_end_row = header_rows[i + 1]
        else:
            max_possible_end_row = sheet.max_row + 1
            
        scan_limit_row = start_data_row + MAX_DATA_ROWS_TO_SCAN
        end_data_row = min(max_possible_end_row, scan_limit_row)

        if start_data_row >= end_data_row:
            all_tables_data.append([])
            continue

        logger.debug(f"{prefix} Table {table_index}: Extracting Data Rows {start_data_row} to {end_data_row - 1}")
        current_table_data: List[RawInvoiceRow] = []

        # HOISTED: These never change per-row — build once per table
        col_letter_to_canonical = {v: k for k, v in column_mapping.items()}
        
        stopped_early = False
        for current_row in range(start_data_row, end_data_row):
            tick("extract_multiple_tables", sub="rows_iterated")
            if stop_col_letter:
                stop_cell_value = sheet[f"{stop_col_letter}{current_row}"].value
                if stop_cell_value is None or (isinstance(stop_cell_value, str) and not stop_cell_value.strip()):
                    logger.debug(f"{prefix} Stopping extraction for Table {table_index} at row {current_row}: Empty cell in stop column '{STOP_EXTRACTION_ON_EMPTY_COLUMN}'.")
                    stopped_early = True
                    break

            if _is_total_row(sheet, current_row, column_mapping):
                logger.info(f"{prefix} Stopping extraction for Table {table_index} at row {current_row}: Total row detected.")
                stopped_early = True
                break

            extracted_row = _extract_row(sheet, current_row, col_letter_to_canonical, parser_mode)
            if extracted_row is not None:
                current_table_data.append(extracted_row)

        if not stopped_early and end_data_row < max_possible_end_row:
            next_row = end_data_row
            next_stop_val = sheet[f"{stop_col_letter}{next_row}"].value if stop_col_letter else None
            stop_col_blank = bool(
                stop_col_letter
                and (next_stop_val is None or (isinstance(next_stop_val, str) and not next_stop_val.strip()))
            )
            if (
                not stop_col_blank
                and not _is_total_row(sheet, next_row, column_mapping)
                and _extract_row(sheet, next_row, col_letter_to_canonical, parser_mode) is not None
            ):
                raise DataValidationError(
                    f"Table {table_index} exceeds maximum scan limit of {MAX_DATA_ROWS_TO_SCAN} rows "
                    f"(additional data found at row {next_row})."
                )

        # Normalize pallet count format IMMEDIATELY upon extraction so all downstream JSON output has 1/0 boundaries
        if current_table_data and parser_mode != "summary":
            data_processor.normalize_pallet_count(current_table_data)

        all_tables_data.append(current_table_data)
        logger.debug(f"{prefix} Successfully stored {len(current_table_data)} rows for Table Index {table_index}.")
        
    # Format pallet counts to "x-y" display format in-place across all extracted tables
    if all_tables_data and parser_mode != "summary":
        total_pallets = sum(
            sum((row.col_pallet_count or 0) for row in table)
            for table in all_tables_data
        )
        data_processor.format_pallet_ranges(all_tables_data, total_pallets)
        
    return all_tables_data


@loop_profiler.watch("find_all_header_rows")
def find_all_header_rows(
    sheet: Worksheet,
    row_range: Tuple[int, int],
    start_after_row: int = 0,
    parser_mode: str = "standard",
) -> List[int]:
    """
    Finds all 1-indexed row numbers containing a header.
    Utilizes the smart _process_row logic to prevent false positives from generic data matching.
    """
    from .validation.presence import validate_no_duplicate_amount_columns

    start_row = max(row_range[0], start_after_row + 1)
    max_row_to_search = min(row_range[1], sheet.max_row)

    if start_row > max_row_to_search:
        return []

    logger.debug(
        f"[find_all_header_rows] Searching for additional headers using smart row scoring "
        f"in rows {start_row}-{max_row_to_search}"
    )

    alias_lookup = get_alias_lookup()
    found_rows: set[int] = set()
    for r_idx in range(start_row, max_row_to_search + 1):
        if r_idx + 1 > sheet.max_row:
            continue
        tick("find_all_header_rows", sub="rows_scanned")
        # Reuse the smart logic that checks for multiple mapped columns
        potential_mapping, score, header_text_matches = _process_row(
            sheet,
            r_idx,
            parser_mode=parser_mode,
            alias_lookup=alias_lookup,
        )
        
        # A valid header row must have:
        # - At least 3 recognizable column mappings
        # - A decent total score
        # - At least 2 columns matched via actual header TEXT (not just data-pattern-only)
        #   This prevents data rows (with pallet IDs, CBM patterns, etc.) from being
        #   falsely detected as header rows.
        if len(potential_mapping) >= 3 and score >= 15 and header_text_matches >= 2:
            validate_no_duplicate_amount_columns(sheet, r_idx, potential_mapping, alias_lookup=alias_lookup)
            found_rows.add(r_idx)
    
    if not found_rows:
        return []

    header_rows = sorted(found_rows)
    logger.info(f"[find_all_header_rows] Found {len(header_rows)} additional header rows at: {header_rows}")
    return header_rows
