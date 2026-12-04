from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Union
from pydantic import BaseModel, ConfigDict, Field


class MappedTableFooter(BaseModel):
    model_config = ConfigDict(extra="allow")

    grand_total: Optional[Dict[str, Any]] = None
    leather_summary: Optional[Any] = None
    weight_summary: Optional[Dict[str, Any]] = None
    pallet_summary_total: Optional[int] = None


class MappedTableData(BaseModel):
    data_rows: List[Dict[str, Any]] = Field(default_factory=list)
    num_data_rows: int = 0
    footer: Optional[MappedTableFooter] = None


VALID_INVOICE_FORMATS = frozenset({"standard", "custom", "daf", "item_merged"})
VALID_PRICING_BASES = frozenset({"sqft", "net_weight"})


@dataclass
class InvoiceMode:
    """Execution mode and formatting configuration for invoice generation."""
    invoice_format: str = "standard"
    pricing_basis: str = "sqft"

    def __init__(
        self,
        invoice_format: str = "standard",
        pricing_basis: str = "sqft",
    ):
        fmt = str(invoice_format or "standard").strip().lower()
        if fmt not in VALID_INVOICE_FORMATS:
            raise ValueError(f"Invalid invoice_format '{invoice_format}'. Must be one of {sorted(VALID_INVOICE_FORMATS)}")

        basis = str(pricing_basis or "sqft").strip().lower()
        if basis not in VALID_PRICING_BASES:
            raise ValueError(f"Invalid pricing_basis '{pricing_basis}'. Must be one of {sorted(VALID_PRICING_BASES)}")

        self.invoice_format = fmt
        self.pricing_basis = basis

    @property
    def DAF_mode(self) -> bool:
        return self.invoice_format == "daf"

    @property
    def custom_mode(self) -> bool:
        return self.invoice_format == "custom"

    @property
    def item_merged_mode(self) -> bool:
        return self.invoice_format == "item_merged"

    @property
    def pricing_net_weight(self) -> bool:
        return self.pricing_basis == "net_weight"

    @classmethod
    def from_dict(cls, data: Optional[Union["InvoiceMode", Dict[str, Any]]] = None) -> "InvoiceMode":
        if isinstance(data, cls):
            return data
        if data is None:
            return cls()
        if not isinstance(data, dict):
            raise ValueError(f"Expected dict or InvoiceMode, got {type(data).__name__}")
        if not data:
            return cls()
        fmt = data.get("invoice_format") or data.get("format")
        if not fmt:
            if data.get("DAF_mode") or data.get("daf") or data.get("DAF"):
                fmt = "daf"
            elif data.get("custom_mode") or data.get("custom"):
                fmt = "custom"
            elif data.get("item_merged_mode") or data.get("item_merged"):
                fmt = "item_merged"
            else:
                fmt = "standard"
        basis = data.get("pricing_basis") or ("net_weight" if data.get("pricing_net_weight") else "sqft")
        return cls(invoice_format=fmt, pricing_basis=basis)



__all__ = [
    "InvoiceMode",
    "MappedTableData",
    "MappedTableFooter",
    "VALID_INVOICE_FORMATS",
    "VALID_PRICING_BASES",
]
