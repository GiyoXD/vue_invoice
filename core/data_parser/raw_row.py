from datetime import date
from decimal import Decimal
from typing import Optional

from pydantic import AliasChoices, BaseModel, ConfigDict, Field

from core.models.invoice_row import InvoiceRow


class RawInvoiceRow(BaseModel):
    """Pre-distribution row where None distinguishes blank/unmapped Excel cells from 0."""

    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    # Identifiers
    col_po: Optional[str] = None
    col_item: Optional[str] = None
    col_production_order_no: Optional[str] = None
    col_batch_no: Optional[str] = None
    col_line_no: Optional[str] = None
    col_reference_code: Optional[str] = None
    col_manual_no: Optional[str] = None
    col_no: Optional[str] = None

    # Metadata & Descriptions
    col_desc: Optional[str] = None
    col_dc: Optional[str] = None
    col_level: Optional[str] = None
    col_grade: Optional[str] = None
    col_direction: Optional[str] = None
    col_static: Optional[str] = None
    col_remarks: Optional[str] = None

    # Counts
    col_qty_pcs: Optional[int] = None
    col_pallet_count: Optional[int] = None
    col_pallet_no: Optional[str] = None
    col_pallet_id: Optional[str] = None
    col_qty_header: Optional[int] = None

    # Measurements & Weights
    col_qty_sf: Optional[Decimal] = None
    col_unit_sf: Optional[Decimal] = None
    col_sqm: Optional[Decimal] = None
    col_net: Optional[Decimal] = None
    col_gross: Optional[Decimal] = None
    col_net_raw: Optional[Decimal] = None
    col_gross_raw: Optional[Decimal] = None
    col_cbm: Optional[Decimal] = None
    col_cbm_raw: Optional[str] = None

    # Financials
    col_unit_price: Optional[Decimal] = None
    col_amount: Optional[Decimal] = None

    # Logistics & Customs
    col_container_no: Optional[str] = None
    col_hs_code: Optional[str] = None
    col_inv_no: Optional[str] = None
    col_inv_date: Optional[date] = None
    col_inv_ref: Optional[str] = None
    col_production_date: Optional[date] = None
    col_date_recipt: Optional[date] = None

    # Internal metadata
    row_num: Optional[int] = Field(
        default=None,
        validation_alias=AliasChoices("_row_num", "row_num"),
        serialization_alias="_row_num",
    )

    def to_invoice_row(self) -> InvoiceRow:
        """Finalize into a strict InvoiceRow with non-optional numeric and string fields."""
        data = {
            name: val
            for name in InvoiceRow.model_fields
            if (val := getattr(self, name)) is not None
        }
        return InvoiceRow.model_validate(data)
