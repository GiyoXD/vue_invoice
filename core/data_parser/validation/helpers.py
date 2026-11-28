import decimal
from typing import Optional, Union
from ..config import HEADER_SEARCH_COL_RANGE
from ..data_processor.cbm import parse_cbm_formula


def _find_first_data_row(sheet, header_row: int, max_scan: int = 10) -> int:
    """Finds the first row index below header_row that contains actual table data."""
    for r in range(header_row + 1, min(header_row + 1 + max_scan, sheet.max_row + 1)):
        has_data = False
        for c in range(HEADER_SEARCH_COL_RANGE[0], HEADER_SEARCH_COL_RANGE[1] + 1):
            val = sheet.cell(row=r, column=c).value
            if val is not None and str(val).strip() != "":
                has_data = True
                break
        if has_data:
            return r
    return header_row + 1


def _is_valid_cell_value(
    val: Optional[Union[decimal.Decimal, int, str]],
    is_numeric: bool = False,
) -> bool:
    """Check if a typed RawInvoiceRow field is present and non-zero when numeric."""
    if val is None:
        return False
    if isinstance(val, (decimal.Decimal, int)):
        return val != 0 if is_numeric else True
    stripped = val.strip()
    if not stripped:
        return False
    if not is_numeric:
        return True
    cbm_val, _ = parse_cbm_formula(stripped)
    return cbm_val is not None and cbm_val != 0
