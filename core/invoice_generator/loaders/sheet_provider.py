# invoice_generator/loaders/sheet_provider.py
import logging
from typing import Any, Dict, Optional
from openpyxl.worksheet.worksheet import Worksheet

from .sheet_input_extractor import SheetInputExtractor
from .data_selector import select_sheet_data
from core.models import InvoiceDocument
from core.invoice_generator.mappers.models import InvoiceMode

logger = logging.getLogger(__name__)


class SheetDataProvider:
    """
    Provides configuration bundles and mapper factories for a specific worksheet by
    delegating to SheetInputExtractor and select_sheet_data.
    """
    
    def __init__(
        self,
        config_loader,
        sheet_name: str,
        worksheet: Worksheet,
        invoice_data: InvoiceDocument,
        args=None,
        pallets: int = 0,
        mode: Optional[InvoiceMode] = None,
        **context_overrides
    ):
        self.config_loader = config_loader
        self.sheet_name = sheet_name
        self.worksheet = worksheet
        self.args = args
        self.invoice_data = invoice_data
        self.pallets = pallets
        self.mode = mode or InvoiceMode()
        self.context_overrides = context_overrides
        
        # Instantiate input extractor
        self._sheet_config = config_loader.get_sheet_config(sheet_name)
        self.input_extractor = SheetInputExtractor(self._sheet_config, sheet_name, args, invoice_data)
        
    def get_style_bundle(self) -> Dict[str, Any]:
        return self.input_extractor.get_style_bundle()
        
    def get_layout_bundle(self) -> Dict[str, Any]:
        return self.input_extractor.get_layout_bundle()
        
    def get_data_bundle(self, table_key: Optional[str] = None) -> Dict[str, Any]:
        return self.input_extractor.get_data_bundle(table_key=table_key)
        
    def create_table_mapper(self, table_key: Optional[str] = None):
        from ..mappers import TableDataMapper
        return TableDataMapper.create_from_bundles(
            data_config=self.get_data_bundle(table_key=table_key),
            layout_config=self.get_layout_bundle(),
            mode=self.mode
        )
        
    def create_footer_mapper(self, table_key: Optional[str] = None):
        from ..mappers import TableFooterMapper
        return TableFooterMapper.create_from_bundles(
            data_config=self.get_data_bundle(table_key=table_key),
            mode=self.mode
        )
        
    def get_all_sheet_configs(self) -> Dict[str, Any]:
        return self.config_loader.get_raw_config().get('layout_bundle', {})
        
    def select_data(self, data_source_type: str) -> Any:
        return select_sheet_data(
            data_source_type=data_source_type,
            invoice_data=self.invoice_data,
            sheet_name=self.sheet_name
        )

