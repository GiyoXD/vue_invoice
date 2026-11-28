import logging
import re
from typing import List

from ..raw_row import RawInvoiceRow

logger = logging.getLogger(__name__)

_XY_RE = re.compile(r"^(\d+)-(\d+)$")


def normalize_pallet_count(table_data: List[RawInvoiceRow]) -> List[RawInvoiceRow]:
    """
    Normalizes ALL pallet count values to binary 1/0.
    """
    prefix = "[normalize_pallet_count]"

    if not table_data:
        return table_data

    has_pallet = any(row.col_pallet_count is not None or row.col_pallet_no is not None for row in table_data)
    if not has_pallet:
        return table_data

    is_xy_format = any(
        row.col_pallet_count is None
        and row.col_pallet_no is not None
        and bool(_XY_RE.match(row.col_pallet_no.strip()))
        for row in table_data
    )

    normalized_count = 0

    if is_xy_format:
        logger.info(f"{prefix} Detected 'x-y' pallet format. Normalizing to 1/0...")
        last_pallet_num = None

        for row in table_data:
            if row.col_pallet_count is not None:
                row.col_pallet_count = 1 if row.col_pallet_count >= 1 else 0
                if row.col_pallet_count == 1:
                    normalized_count += 1
                continue

            raw_str = (row.col_pallet_no or "").strip()
            if not raw_str:
                row.col_pallet_count = 0
                continue

            match = _XY_RE.match(raw_str)
            if match:
                pallet_num = int(match.group(1))
                if pallet_num != last_pallet_num:
                    row.col_pallet_count = 1
                    last_pallet_num = pallet_num
                    normalized_count += 1
                else:
                    row.col_pallet_count = 0
            else:
                # Business invariant: columns are strictly single-format; if x-y format is used,
                # all valid pallet rows contain a hyphen. This numeric fallback is purely defensive
                # for unexpected non-hyphen entries.
                try:
                    row.col_pallet_count = 1 if int(float(raw_str)) >= 1 else 0
                    if row.col_pallet_count == 1:
                        normalized_count += 1
                except (ValueError, TypeError):
                    row.col_pallet_count = 0
    else:
        logger.debug(f"{prefix} Normalizing plain pallet values to 1/0...")
        # Business invariant: plain format columns already represent binary 1/0 boundary flags
        # (1 = new pallet start, 0 = continuation/blank). They are NOT sequential pallet IDs
        # (e.g. 1, 1, 2, 2), so sequential deduplication across rows is intentionally not needed.
        for row in table_data:
            raw_val = row.col_pallet_count
            if raw_val is None:
                row.col_pallet_count = 0
                continue
            row.col_pallet_count = 1 if raw_val >= 1 else 0
            if row.col_pallet_count == 1:
                normalized_count += 1

    logger.info(f"{prefix} Normalized {len(table_data)} rows → {normalized_count} pallet boundaries detected.")
    return table_data


def format_pallet_counts_to_xy(
    processed_tables: List[List[RawInvoiceRow]],
    total_pallets: int
) -> None:
    """
    Formats col_pallet_count from 1/0 binary flags into "x-y" strings (e.g. "3-19")
    in-place across all tables.
    """
    starting_pallet_order = 0

    for table_data in processed_tables:
        pallet_order = starting_pallet_order
        carry_value = ""
        table_pallet_count = 0

        for row in table_data:
            numeric_val = row.col_pallet_count or 0
            if numeric_val == 1:
                pallet_order += 1
                table_pallet_count += 1
                formatted_val = f"{pallet_order}-{total_pallets}"
                row.col_pallet_no = formatted_val
                carry_value = formatted_val
            else:
                row.col_pallet_no = carry_value

        starting_pallet_order += table_pallet_count
