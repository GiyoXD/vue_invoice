import logging
import re
from pathlib import Path
from typing import Any, Dict, List, Optional
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS

logger = logging.getLogger(__name__)


# --- File Configuration ---
INPUT_EXCEL_FILE = "JF.xlsx" # Or specific name for this format, e.g., "JF_Data_2024.xlsx"

# --- Sheet Parsing Configuration ---
# Row/Column range to search for the header
# Adjusted to a more realistic range to improve performance and avoid matching stray text.
HEADER_SEARCH_ROW_RANGE = (1, 50)
HEADER_SEARCH_COL_RANGE = (1, 30) # Increased range slightly, adjust if many columns
# Static pattern to identify a cell within the header row.
# PO column is the universal anchor — every table header has it.
HEADER_IDENTIFICATION_PATTERN = r"(po)"


EXPECTED_HEADER_DATA_TYPES = {
    'col_po': ['string', 'numeric'],
    'col_item': ['string'], # Production Order is always a string that matches the pattern
    'col_desc': ['string'],
    'col_qty_pcs': ['numeric'],
    'col_net': ['numeric'],
    'col_gross': ['numeric'],
    'col_unit_price': ['numeric'],
    'col_amount': ['numeric'],
    'col_qty_sf': ['numeric'],
    'col_cbm': ['numeric', 'string'], # CBM can be a number or a string like '1*2*3'
    'col_dc': ['string'],
    'col_batch_no': ['string'],
    'col_line_no': ['string'],
    'col_direction': ['string'],
    'col_production_date': ['string'],
    'col_production_order_no': ['string'],
    'col_reference_code': ['string'],
    'col_level': ['string'],
    'col_pallet_count': ['numeric', 'string'],
    'col_pallet_no': ['string', 'numeric'],
    'col_pallet_id': ['string', 'numeric'],
    'col_manual_no': ['string'],
    'col_remarks': ['string'],
    'col_inv_no': ['string'],
    'col_inv_date': ['string', 'numeric', 'date'], # Invoice date can be a string or numeric date
    'col_inv_ref': ['string'],
    'col_container_no': ['string'],
    'col_unit_sf': ['numeric'],
    'col_hs_code': ['string', 'numeric'],
    'col_no': ['string', 'numeric'],
    'col_static': ['string'],
    'col_sqm': ['numeric'],
    'col_qty_header': ['string', 'numeric'],
    'col_date_recipt': ['string', 'numeric', 'date']
}

_DEFAULT_HEADER_KEYWORDS: Dict[str, tuple[str, ...]] = {
    "col_desc": ("产品名称", "品名", "PRODUCT", "DESCRIPTION", "DESC"),
    "col_item": ("ITEM NO.", "ITEM NO", "ITEM", "货号", "项目"),
    "col_po": ("PO NO.", "PO NO", "PO", "采购单号", "订单号"),
    "col_pallet_count": ("PALLET", "托数", "拖数", "件数", "PALLETS"),
    "col_net": ("NW", "N.W.", "NET WEIGHT", "净重"),
    "col_gross": ("GW", "G.W.", "GROSS WEIGHT", "毛重"),
    "col_cbm": ("CBM", "体积", "M3"),
    "col_unit_price": ("单价 USD", "单价", "UNIT PRICE", "PRICE"),
    "col_amount": ("金额", "总价", "AMOUNT", "TOTAL AMOUNT"),
}

# --- Header Validation Configuration ---
_PALLET_ID_PATTERN = r'^0[12]T\d{7,9}(-\d{2})?$'

EXPECTED_HEADER_PATTERNS = {
    'col_production_order_no': [
        r'^(25|26|27)\d{5}-\d{2}$',
    ],
    'col_cbm': [
        r'^\d+(\.\d+)?\*\d+(\.\d+)?\*\d+(\.\d+)?$'
    ],
    # This pattern is now a fallback for the specific value check below
    'col_pallet_count': [
        r'^1$'
    ],
    # Pallet ID format: 01T/02T + 7-9 digits, optional -NN suffix (e.g. 01T26052605, 01T2611104, 01T26052605-01)
    'col_pallet_id': [
        _PALLET_ID_PATTERN,
    ],
    'col_remarks': [r'^\D+$'],  # Non-numeric characters only
}

EXPECTED_HEADER_VALUES = {
    # If a column header maps to 'col_pallet_count', the data value below it MUST be 1.
    # Otherwise, the column will be ignored for the 'col_pallet_count' mapping.
    'col_pallet_count': [1]
}

HEADERLESS_COLUMN_PATTERNS = {
    # If an empty header cell has data below it that looks like "number*number*number",
    # map it as the 'col_cbm' column.
    'col_cbm': [
        r'^\d+(\.\d+)?\*\d+(\.\d+)?\*\d+(\.\d+)?$',
    ],
    # TTX PO strong data pattern. Even if the header is generic (like "PO"), 
    # matching this data pattern will override it and map to col_production_order_no
    'col_production_order_no': [
        r'^(25|26|27)\d{5}-\d{2}$',
    ],
    # Pallet ID: auto-detect by data pattern (e.g. 01T26052605, 01T2611104, 02T26052306)
    # Works even without header text, just like CBM.
    'col_pallet_id': [
        _PALLET_ID_PATTERN,
    ],
    'col_amount': [
        r'^\d{2,}(,\d{3})*\.\d{2}$',
    ],
}



# --- Data Extraction Configuration ---
# Choose a column likely to be empty *only* when the data rows truly end.
# 'item' is often a good candidate if item codes are always present for data rows.
STOP_EXTRACTION_ON_EMPTY_COLUMN = 'col_item'
# Safety limit for the number of data rows to read below the header within a table
MAX_DATA_ROWS_TO_SCAN = 1000

# --- Data Processing Configuration ---
# List of canonical header names for columns where values should be distributed
# CBM processing/distribution depends on the 'col_cbm' mapping above and if the column contains L*W*H strings
COLUMNS_TO_DISTRIBUTE = ["col_net", "col_gross", "col_cbm"] # Include 'col_cbm' if you want to distribute calculated CBM values

# The canonical header name of the column used for proportional distribution
DISTRIBUTION_BASIS_COLUMN = "col_qty_pcs"

# --- DAF Compounding Configuration ---
DAF_CHUNK_SIZE = 2  # How many items per group (e.g., PO1\\PO2)
DAF_INTRA_CHUNK_SEPARATOR = "/"  # Separator within a group (e.g., DOUBLE BACKSLASH)
DAF_INTER_CHUNK_SEPARATOR = "\n"  # Separator between groups (e.g., newline)

# --- Aggregation Strategy Configuration ---
# List or Tuple of *workbook filename* prefixes (case-sensitive) that trigger CUSTOM aggregation.
# Custom aggregation sums 'col_qty_sf' and 'col_amount' based ONLY on 'col_po' and 'col_item'.
# Standard aggregation sums 'col_qty_sf' based on 'col_po', 'col_item', and 'col_unit_price'.
# Example: If INPUT_EXCEL_FILE is "JF_Report_Q1.xlsx", it will match "JF".
CUSTOM_AGGREGATION_WORKBOOK_PREFIXES = () # Renamed Variable

def _append_unique(target_map: Dict[str, List[str]], col_id: str, alias: str) -> None:
    aliases = target_map.setdefault(col_id, [])
    if alias not in aliases:
        aliases.append(alias)


def build_target_headers_map(mapping_config: Dict[str, Any]) -> Dict[str, List[str]]:
    """Build {col_id: [header_aliases...]} purely from a global mapping config dict."""
    raw_htm = mapping_config.get("header_text_mappings", {})
    if (
        isinstance(raw_htm, dict)
        and "mappings" in raw_htm
        and isinstance(raw_htm["mappings"], dict)
        and "col_id" not in raw_htm["mappings"]
    ):
        raise ValueError(
            "Legacy nested 'mappings' in header_text_mappings. Fail fast: payload must be flat {header: col_id}."
        )

    target_map: Dict[str, List[str]] = {}

    # Source 1: header_text_mappings (explicit text -> col_id)
    mappings = raw_htm if isinstance(raw_htm, dict) else {}
    for header, canonical in mappings.items():
        target_canonical = canonical.get("col_id") if isinstance(canonical, dict) else canonical
        target_canonical = str(target_canonical).strip() if target_canonical is not None else ""
        if target_canonical:
            _append_unique(target_map, target_canonical, header)

    # Source 2: shipping_header_map (col_id -> {keywords})
    col_defs = mapping_config.get("shipping_header_map", {})
    if isinstance(col_defs, dict):
        for col_id, props in col_defs.items():
            if not isinstance(props, dict):
                continue
            for keyword in props.get("keywords", []):
                _append_unique(target_map, col_id, keyword)

    # Source 3: baseline Chinese & English default header keywords
    for col_id, keywords in _DEFAULT_HEADER_KEYWORDS.items():
        target_map.setdefault(col_id, [])
        for keyword in keywords:
            _append_unique(target_map, col_id, keyword)

    return target_map


def load_target_headers_map(db=None) -> Dict[str, List[str]]:
    """Load global mapping config from database (via mapping_cache) and build header map."""
    from core.database.db_manager import get_global_mapping_config

    data = get_global_mapping_config(db)
    return build_target_headers_map(data)


def _extract_decimals_from_config(
    config_data: Dict[str, Any],
    defaults: Dict[str, int],
) -> Dict[str, int]:
    """Extract column decimal precision overrides from blueprint config data."""
    from core.invoice_generator.utils.formula_formatter import extract_decimal_places

    decimals_result = dict(defaults)

    meta = config_data.get("_meta")
    meta_decimals = meta.get("decimals") if isinstance(meta, dict) else None
    if isinstance(meta_decimals, dict) and meta_decimals:
        for col_id, val in meta_decimals.items():
            if isinstance(val, int) and not isinstance(val, bool):
                decimals_result[col_id] = val
            elif isinstance(val, (float, str)) and str(val).isdigit():
                decimals_result[col_id] = int(val)
        return decimals_result

    styling_bundle = config_data.get("styling_bundle")
    if not isinstance(styling_bundle, dict):
        return decimals_result

    for sheet_name, sheet_cfg in styling_bundle.items():
        if sheet_name.startswith("_") or sheet_name == "defaults" or not isinstance(sheet_cfg, dict):
            continue
        columns = sheet_cfg.get("columns")
        if not isinstance(columns, dict):
            continue
        for col_id, col_props in columns.items():
            if not isinstance(col_props, dict):
                continue
            fmt = col_props.get("format")
            if not fmt:
                continue
            dec = extract_decimal_places(fmt)
            if dec is not None:
                decimals_result[col_id] = dec

    return decimals_result


def get_customer_decimals(input_filename: Optional[str]) -> Dict[str, int]:
    """
    Attempts to resolve customer blueprint from database using customer prefix
    extracted from filename (e.g. 'JF' from 'JF26024.xlsx').

    Extracts '_meta.decimals' if present, or extracts from 'styling_bundle' using
    'extract_decimal_places' from core.invoice_generator.utils.formula_formatter.

    Fallback default: {"col_amount": 2, "col_qty_sf": 2, "col_unit_price": 2}.
    """
    fallback: Dict[str, int] = dict(DEFAULT_CUSTOMER_DECIMALS)
    if not input_filename:
        logger.debug("No input_filename provided for decimal resolution. Using fallback defaults.")
        return fallback

    stem = Path(input_filename).stem

    # Check for variant locale suffixes
    locale = "KH"
    for suffix in ("_KH", "_VN"):
        if suffix in stem.upper():
            locale = suffix.lstrip('_')
            break

    clean_stem = re.sub(r'(_KH|_VN)$', '', stem, flags=re.IGNORECASE)
    match = re.match(r'^([a-zA-Z\-_]+)', clean_stem)
    prefix = match.group(1).rstrip('-_') if match else None

    if not prefix:
        logger.debug(f"Could not extract customer prefix from filename '{input_filename}'. Using fallback decimals.")
        return fallback

    from core.database.db_manager import SessionLocal
    from core.database.repositories import BlueprintRepository

    db = SessionLocal()
    config_data: Optional[Dict[str, Any]] = None
    try:
        repo = BlueprintRepository(db)
        row = repo.get_blueprint(prefix, locale)
        if not row and locale != "KH":
            row = repo.get_blueprint(prefix, "KH")
        if not row:
            variants = repo.get_customer_variants(prefix)
            if variants:
                row = variants[0]
        if row and row.config_json:
            config_data = row.config_json
    finally:
        db.close()

    if not config_data:
        logger.debug(f"No blueprint config found in database for customer prefix '{prefix}'. Using fallback decimals.")
        return fallback

    decimals_result = _extract_decimals_from_config(config_data, fallback)
    logger.debug(f"Resolved customer decimals for '{prefix}': {decimals_result}")
    return decimals_result
