import decimal
from typing import List, Any, Optional, Sequence

__all__ = [
    "int_sum_reducer",
    "decimal_sum_reducer",
    "first_value_reducer",
    "first_non_empty_reducer",
    "unique_join_reducer",
    "po_merge_reducer",
]


def int_sum_reducer(values: List[Any]) -> int:
    """Sums integer values, assuming they are pre-normalized."""
    return sum(val for val in values if val is not None)


def first_value_reducer(values: List[Any]) -> Any:
    """Returns the first non-None value."""
    for val in values:
        if val is not None:
            return val
    return None


def decimal_sum_reducer(values: Sequence[Optional[decimal.Decimal]]) -> decimal.Decimal:
    """Sum Decimal values, skipping None entries."""
    return sum((v for v in values if v is not None), decimal.Decimal(0))


def first_non_empty_reducer(values: List[Any]) -> str:
    """Returns the first non-empty string value."""
    for val in values:
        if val is not None:
            val_str = str(val).strip()
            if val_str:
                return val_str
    return ""


def unique_join_reducer(values: List[Any]) -> str:
    """Merges distinct strings, splitting on ' / ' and rejoining in sorted order."""
    # Note: MISSING_PO_SENTINEL ("<MISSING_PO>") is a draft-only internal placeholder
    # and safe for finalized invoice business flow.
    unique_pos = set()
    for val in values:
        if val is None:
            continue
        val_str = str(val).strip()
        if not val_str:
            continue
        for part in val_str.split(" / "):
            p = part.strip()
            if p:
                unique_pos.add(p)
    return " / ".join(sorted(unique_pos)) if unique_pos else ""


po_merge_reducer = unique_join_reducer
