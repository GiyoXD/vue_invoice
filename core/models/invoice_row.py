from datetime import date
from decimal import Decimal
from typing import FrozenSet, Optional

from pydantic import AliasChoices, BaseModel, ConfigDict, Field

DECIMAL_FIELDS: FrozenSet[str] = frozenset({
    "col_qty_sf",
    "col_unit_sf",
    "col_sqm",
    "col_net",
    "col_gross",
    "col_net_raw",
    "col_gross_raw",
    "col_cbm",
    "col_unit_price",
    "col_amount",
})


class InvoiceRow(BaseModel):
    """Canonical post-distribution invoice detail row."""

    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    # Identifiers
    col_po: str = ""
    col_item: str = ""
    col_production_order_no: str = ""
    col_batch_no: str = ""
    col_line_no: str = ""
    col_reference_code: str = ""
    col_manual_no: str = ""
    col_no: str = ""

    # Metadata & Descriptions
    col_desc: str = ""
    col_dc: str = ""
    col_level: str = ""
    col_grade: str = ""
    col_direction: str = ""
    col_static: str = ""
    col_remarks: str = ""

    # Counts
    col_qty_pcs: int = 0
    col_pallet_count: int = 0
    col_pallet_no: str = ""
    col_pallet_id: str = ""
    col_qty_header: int = 0

    # Measurements & Weights
    col_qty_sf: Decimal = Decimal(0)
    col_unit_sf: Decimal = Decimal(0)
    col_sqm: Decimal = Decimal(0)
    col_net: Decimal = Decimal(0)
    col_gross: Decimal = Decimal(0)
    col_net_raw: Decimal = Decimal(0)
    col_gross_raw: Decimal = Decimal(0)
    col_cbm: Decimal = Decimal(0)
    col_cbm_raw: str = ""

    # Financials
    col_unit_price: Decimal = Decimal(0)
    col_amount: Decimal = Decimal(0)

    # Logistics & Customs
    col_container_no: str = ""
    col_hs_code: str = ""
    col_inv_no: str = ""
    col_inv_date: Optional[date] = None
    col_inv_ref: str = ""
    col_production_date: Optional[date] = None
    col_date_recipt: Optional[date] = None

    # Internal metadata (serialized as "_row_num" in JSON)
    row_num: int = Field(
        default=0,
        validation_alias=AliasChoices("_row_num", "row_num"),
        serialization_alias="_row_num",
    )
