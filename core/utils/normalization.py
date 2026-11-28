import decimal
from typing import Dict, List, Union
from core.models.invoice_document import DEFAULT_CUSTOMER_DECIMALS
from core.models.invoice_row import InvoiceRow, DECIMAL_FIELDS
from core.data_parser.raw_row import RawInvoiceRow


def quantize_decimal(val: decimal.Decimal, places: int = 2) -> decimal.Decimal:
    """Quantize a Decimal value to the specified decimal places."""
    exp = decimal.Decimal(10) ** -places
    return val.quantize(exp, rounding=decimal.ROUND_HALF_UP)


def normalize_table_types(
    table_data: Union[List[InvoiceRow], List[RawInvoiceRow]],
    decimals_map: Dict[str, int] = DEFAULT_CUSTOMER_DECIMALS,
) -> Union[List[InvoiceRow], List[RawInvoiceRow]]:
    exps = {
        col: decimal.Decimal(10) ** -places
        for col, places in decimals_map.items()
        if col in DECIMAL_FIELDS
    }
    for row in table_data:
        for col, exp in exps.items():
            val = getattr(row, col)
            if val is not None:
                setattr(row, col, val.quantize(exp, rounding=decimal.ROUND_HALF_UP))
    return table_data
