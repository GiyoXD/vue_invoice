from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Any, Optional, Union

from core.models import InvoiceDocument
from core.invoice_generator.mappers.models import InvoiceMode

@dataclass
class GenerationOptions:
    """Encapsulates all generation mode flags and output options."""
    daf_mode: bool = False
    custom_mode: bool = False
    item_merged_mode: bool = False
    enable_auto_fit: bool = True
    split_sheets: bool = False
    return_bytes: bool = False
    explicit_config_data: Optional[Dict[str, Any]] = None
    explicit_template_json_data: Optional[Dict[str, Any]] = None
    explicit_template_xlsx_bytes: Optional[bytes] = None

    def to_invoice_mode(self, pricing_net_weight: bool = False) -> InvoiceMode:
        invoice_format = (
            "daf" if self.daf_mode else
            "custom" if self.custom_mode else
            "item_merged" if self.item_merged_mode else
            "standard"
        )
        pricing_basis = "net_weight" if pricing_net_weight else "sqft"
        return InvoiceMode(invoice_format=invoice_format, pricing_basis=pricing_basis)

@dataclass
class InvoicePathConfig:
    """Configures primary input/output files and search directories."""
    input_data_path: Path
    output_path: Path
    template_dir: Optional[Path] = None
    config_dir: Optional[Path] = None

@dataclass
class ExplicitOverrides:
    """Manual overrides to skip resolution (direct data, manual templates)."""
    explicit_config_path: Optional[Path] = None
    explicit_template_path: Optional[Path] = None
    input_data_dict: Optional[Union[Dict[str, Any], InvoiceDocument]] = None

@dataclass
class InvoiceGenerationRequest:
    """Aggregates all inputs required to run the invoice generation pipeline."""
    paths: InvoicePathConfig
    overrides: ExplicitOverrides
    options: GenerationOptions = field(default_factory=GenerationOptions)
