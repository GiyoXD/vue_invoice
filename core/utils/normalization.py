import decimal
from typing import Dict, List, Union
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS
from core.models.invoice_row import InvoiceRow, _DECIMAL_FIELDS


def quantize_decimal(val: Union[decimal.Decimal, float, int, str], places: int = 2) -> decimal.Decimal:
    exp = decimal.Decimal(10) ** -places
    d = val if isinstance(val, decimal.Decimal) else decimal.Decimal(str(val))
    return d.quantize(exp, rounding=decimal.ROUND_HALF_UP)


def normalize_table_types(
    table_data: List[InvoiceRow],
    decimals_map: Dict[str, int] = DEFAULT_CUSTOMER_DECIMALS,
) -> List[InvoiceRow]:
    exps = {
        col: decimal.Decimal(10) ** -places
        for col, places in decimals_map.items()
        if col in _DECIMAL_FIELDS
    }
    for row in table_data:
        for col, exp in exps.items():
            val = row.get(col)
            if val is not None:
                d = val if isinstance(val, decimal.Decimal) else decimal.Decimal(str(val))
                row[col] = d.quantize(exp, rounding=decimal.ROUND_HALF_UP)
    return table_data
