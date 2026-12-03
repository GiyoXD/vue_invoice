from decimal import Decimal
from pydantic import BaseModel, ConfigDict


class AggregationRow(BaseModel):
    """Typed row for standard, custom, manifest_by_pallet_per_po, and item_merged views."""

    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    col_po: str = ""
    col_item: str = ""
    col_desc: str = ""
    col_dc: str = ""
    col_qty_pcs: int = 0
    col_pallet_count: int = 0
    col_qty_sf: Decimal = Decimal(0)
    col_unit_price: Decimal = Decimal(0)
    col_amount: Decimal = Decimal(0)
    col_net: Decimal = Decimal(0)
    col_gross: Decimal = Decimal(0)
    col_cbm: Decimal = Decimal(0)
    col_amount_original: Decimal = Decimal(0)
    col_discount: Decimal = Decimal(0)


class DafRow(BaseModel):
    """Typed row for DAF compounding view."""

    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    col_po: str = ""
    col_item: str = ""
    col_desc: str = ""
    col_leather_type: str = ""
    col_qty_sf: Decimal = Decimal(0)
    col_amount: Decimal = Decimal(0)
    col_net: Decimal = Decimal(0)
    col_dc: str = ""
    material_type: str = "normal"
