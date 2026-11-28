from decimal import Decimal
from typing import Any, Dict, List, Union
from pydantic import AliasChoices, BaseModel, ConfigDict, Field, computed_field

from .aggregation_row import AggregationRow, DafRow
from .invoice_row import InvoiceRow


DEFAULT_CUSTOMER_DECIMALS: Dict[str, int] = {
    "col_amount": 2,
    "col_qty_sf": 2,
    "col_unit_price": 2,
    "col_net": 2,
    "col_gross": 2,
    "col_cbm": 2,
}


class InvoiceInfo(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    col_inv_no: str = Field(default="", validation_alias=AliasChoices("col_inv_no", "inv_no"))
    col_inv_date: str = Field(default="", validation_alias=AliasChoices("col_inv_date", "inv_date"))
    col_inv_ref: str = Field(default="", validation_alias=AliasChoices("col_inv_ref", "inv_ref"))


class FooterTotals(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True, extra="allow")

    col_amount: Decimal = Decimal(0)
    col_qty_sf: Decimal = Decimal(0)
    col_net: Decimal = Decimal(0)
    col_gross: Decimal = Decimal(0)
    col_cbm: Decimal = Decimal(0)
    col_qty_pcs: int = 0
    col_pallet_count: int = 0
    multiple: str = ""


class FooterData(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True, extra="allow")

    grand_total: FooterTotals = Field(
        default_factory=FooterTotals,
        validation_alias=AliasChoices("grand_total", "grand_total_footer"),
    )
    table_totals: List[FooterTotals] = Field(
        default_factory=list,
        validation_alias=AliasChoices("table_totals", "table_footer_data"),
    )
    leather_summary: List[Dict[str, Any]] = Field(default_factory=list)


class Aggregations(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    standard: List[AggregationRow] = Field(default_factory=list)
    custom: List[AggregationRow] = Field(default_factory=list)
    manifest_by_pallet_per_po: List[AggregationRow] = Field(
        default_factory=list,
        validation_alias=AliasChoices("manifest_by_pallet_per_po", "per_po"),
    )
    daf: List[DafRow] = Field(
        default_factory=list,
        validation_alias=AliasChoices("daf", "aggregation_DAF", "aggregation_daf"),
    )
    item_merged: List[AggregationRow] = Field(default_factory=list)

    @property
    def all_views(self) -> List[Union[List[AggregationRow], List[DafRow]]]:
        return [
            self.standard,
            self.custom,
            self.manifest_by_pallet_per_po,
            self.daf,
            self.item_merged,
        ]


class InvoiceMetadata(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True, extra="allow")

    filename: str = Field(default="", validation_alias=AliasChoices("filename", "workbook_filename"))
    client_prefix: str = ""
    worksheet_name: str = ""
    customer_name: str = ""
    DAF_compounding_input_mode: str = "custom"
    DAF_chunk_size: int = 15
    DAF_intra_separator: str = " "
    DAF_inter_separator: str = "; "
    timestamp: str = ""
    warnings: List[str] = Field(default_factory=list)
    pricing_net_weight: bool = False

    @computed_field
    @property
    def workbook_filename(self) -> str:
        return self.filename


class InvoiceDocument(BaseModel):
    model_config = ConfigDict(populate_by_name=True, validate_assignment=True)

    metadata: InvoiceMetadata = Field(default_factory=InvoiceMetadata)
    detail_tables: List[List[InvoiceRow]] = Field(default_factory=list)
    aggregations: Aggregations = Field(default_factory=Aggregations)
    footer_data: FooterData = Field(default_factory=FooterData)
    invoice_info: InvoiceInfo = Field(default_factory=InvoiceInfo)
    price_adjustment: List[Any] = Field(default_factory=list)
    customer_decimals: Dict[str, int] = Field(default_factory=lambda: dict(DEFAULT_CUSTOMER_DECIMALS))

    @property
    def detail_rows(self) -> List[InvoiceRow]:
        return [row for table in self.detail_tables for row in table]

