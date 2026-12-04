from dataclasses import dataclass, field
from typing import Any, Dict, Optional

from openpyxl.worksheet.worksheet import Worksheet

from core.invoice_generator.mappers.models import InvoiceMode
from core.models import InvoiceDocument
from core.models.template_document import TemplateLayout


@dataclass
class ProcessorContext:
    """Inputs required to process a single worksheet."""
    worksheet: Worksheet
    sheet_name: str
    sheet_config: Dict[str, Any]
    data_source_type: str
    invoice_data: InvoiceDocument
    mode: InvoiceMode = field(default_factory=InvoiceMode)
    template_layout: Optional[TemplateLayout] = None
