import logging
import decimal
from collections.abc import Sequence
from typing import List, Dict, Any, Optional, Tuple, cast
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS
from core.utils.normalization import quantize_decimal
from .engine import RowLike, get_row_value
from .reducers import decimal_sum_reducer
from .schema import (
    DAFCompoundingResult,
    DAF_CHUNK_COLUMNS,
    DAF_SUM_COLUMNS,
    MISSING_PO_SENTINEL,
    MISSING_ITEM_SENTINEL,
)

logger = logging.getLogger(__name__)

FinalDAFResultType = List[DAFCompoundingResult]

__all__ = ["perform_DAF_compounding", "DAFCompoundingResult", "FinalDAFResultType"]


def format_chunks(items: List[str], size: int, item_sep: str, line_sep: str) -> str:
    if not items:
        return ""
    if size <= 0:
        raise ValueError("size must be > 0")
    return line_sep.join(
        item_sep.join(str(it) for it in items[i:i + size])
        for i in range(0, len(items), size)
    )


def _split_by_material(
    data: Sequence[RowLike],
) -> List[Tuple[str, List[RowLike]]]:
    buffalo_rows: List[RowLike] = []
    normal_rows: List[RowLike] = []
    for r in data:
        if "BUFFALO" in str(get_row_value(r, "col_desc") or "").upper():
            buffalo_rows.append(r)
        else:
            normal_rows.append(r)

    result: List[Tuple[str, List[RowLike]]] = []
    if buffalo_rows:
        result.append(("buffalo", buffalo_rows))
    if normal_rows:
        result.append(("normal", normal_rows))
    return result


def _split_by_po_chunks(
    data: Sequence[RowLike],
) -> List[Tuple[str, List[RowLike]]]:
    pos = sorted({
        (str(get_row_value(r, "col_po")).strip() if get_row_value(r, "col_po") is not None else "") or MISSING_PO_SENTINEL
        for r in data
    })
    if len(pos) <= 7:
        return [("po_chunk", list(data))]

    mid = (len(pos) + 1) // 2
    first_half_pos = set(pos[:mid])
    chunk_0: List[RowLike] = []
    chunk_1: List[RowLike] = []
    for r in data:
        po_val = get_row_value(r, "col_po")
        po_key = (str(po_val).strip() if po_val is not None else "") or MISSING_PO_SENTINEL
        if po_key in first_half_pos:
            chunk_0.append(r)
        else:
            chunk_1.append(r)

    return [("po_chunk", chunk_0), ("po_chunk", chunk_1)]


def _create_empty_row(material_type: str = "normal") -> DAFCompoundingResult:
    row = {
        **{col: "" for col in DAF_CHUNK_COLUMNS},
        "col_desc": "",
        "col_leather_type": "",
        **{col: decimal.Decimal(0) for col in DAF_SUM_COLUMNS},
        "material_type": material_type,
    }
    return cast(DAFCompoundingResult, row)


def perform_DAF_compounding(
    data: Sequence[RowLike],
    chunk_size: int = 2,
    item_separator: str = "/",
    line_separator: str = "\n",
    decimals_map: Optional[Dict[str, int]] = None,
) -> FinalDAFResultType:
    prefix = "[perform_DAF_compounding]"
    logger.debug(f"{prefix} Starting DAF Compounding directly from row data.")

    if chunk_size <= 0:
        chunk_size = 2

    if item_separator is None:
        item_separator = "/"
    if line_separator is None:
        line_separator = "\n"

    if not data:
        logger.warning(f"{prefix} Input data list is empty. Returning default empty DAF groups.")
        empty = _create_empty_row()
        return [empty]

    # Business Note: When descriptions exist (has_desc is True), PO chunking is
    # intentionally ignored by design. Output splits strictly by material (buffalo vs normal/cow).
    has_desc = any(get_row_value(r, "col_desc") and str(get_row_value(r, "col_desc")).strip() for r in data)
    buckets = _split_by_material(data) if has_desc else _split_by_po_chunks(data)

    sentinel_map = {
        "col_po": MISSING_PO_SENTINEL,
        "col_item": MISSING_ITEM_SENTINEL,
    }

    eff_decimals = {**DEFAULT_CUSTOMER_DECIMALS, **(decimals_map or {})}

    results: FinalDAFResultType = []
    for mat_type, g_rows in buckets:
        if not g_rows:
            continue

        res: DAFCompoundingResult = _create_empty_row(mat_type)
        res_dict = cast(Dict[str, Any], res)

        for col in DAF_CHUNK_COLUMNS:
            sentinel = sentinel_map.get(col)
            exclusions = {"", sentinel} if sentinel else {""}
            col_items = sorted({
                str(get_row_value(r, col)).strip()
                for r in g_rows
                if get_row_value(r, col) is not None and str(get_row_value(r, col)).strip() != ""
            } - exclusions)
            res_dict[col] = format_chunks(col_items, chunk_size, item_separator, line_separator)

        if has_desc:
            descs = sorted({str(get_row_value(r, "col_desc") or "").strip() for r in g_rows} - {""})
            res_dict["col_desc"] = format_chunks(descs, 1, "", "\n")
        res_dict["col_leather_type"] = "BUFFALO LEATHER" if mat_type == "buffalo" else "COW LEATHER"

        for col in DAF_SUM_COLUMNS:
            summed = decimal_sum_reducer([get_row_value(r, col) for r in g_rows])
            places = eff_decimals.get(col, 2)
            res_dict[col] = quantize_decimal(summed, places=places)

        results.append(res)

    logger.info(f"{prefix} DAF Compounding complete ({len(results)} chunks created).")
    return results
