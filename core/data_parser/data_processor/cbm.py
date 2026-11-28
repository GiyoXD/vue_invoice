import logging
import decimal
import re
from typing import List, Optional, Tuple
from ..raw_row import RawInvoiceRow

_CBM_DIM_SPLIT_RE = re.compile(r"[*xX]")


def parse_cbm_formula(formula: str) -> Tuple[Optional[decimal.Decimal], Optional[str]]:
    """Parse an 'L*W*H' or 'LxWxH' formula string into (volume, cleaned_formula)."""
    cleaned = formula.strip().lstrip("=").strip()
    if not cleaned:
        return None, None
    parts = [p.strip() for p in _CBM_DIM_SPLIT_RE.split(cleaned)]
    if len(parts) != 3 or not all(parts):
        return None, None

    dims: List[decimal.Decimal] = []
    for part in parts:
        try:
            dim = decimal.Decimal(part.replace(",", ""))
        except (decimal.InvalidOperation, ValueError):
            return None, None
        if dim.is_nan() or dim.is_infinite():
            return None, None
        dims.append(dim)

    try:
        prod = dims[0] * dims[1] * dims[2]
    except (decimal.InvalidOperation, decimal.OverflowError):
        return None, None
    if prod.is_nan() or prod.is_infinite():
        return None, None
    return prod, cleaned


def process_cbm_column(raw_data: List[RawInvoiceRow]) -> List[RawInvoiceRow]:
    """
    Populate col_cbm from col_cbm_raw dimension formulas ('L*W*H' or 'LxWxH')
    when col_cbm is still None.
    """
    prefix = "[process_cbm_column]"

    if not raw_data:
        logging.debug(f"{prefix} Input data is empty. Skipping CBM calculation.")
        return raw_data

    has_cbm = any((row.col_cbm is not None or row.col_cbm_raw is not None) for row in raw_data)
    if not has_cbm:
        logging.debug(f"{prefix} No 'col_cbm' column found in this table's extracted data. Skipping CBM calculation.")
        return raw_data

    for row in raw_data:
        if row.col_cbm is not None or row.col_cbm_raw is None:
            continue

        cbm_val, cleaned_formula = parse_cbm_formula(row.col_cbm_raw)
        if cbm_val is not None:
            row.col_cbm = cbm_val
            if cleaned_formula is not None:
                row.col_cbm_raw = cleaned_formula

    calculated_count = sum(1 for row in raw_data if row.col_cbm is not None)
    logging.debug(f"[CBM] Calculated volume for {calculated_count} rows")
    return raw_data
