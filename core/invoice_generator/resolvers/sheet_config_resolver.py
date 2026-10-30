# invoice_generator/config/sheet_config_resolver.py
import logging
from typing import Any, Dict, Optional
from openpyxl.worksheet.worksheet import Worksheet

from .bundle import BundleResolver
from .data_router import get_data_source_for_type
from core.models import InvoiceDocument
from core.invoice_generator.mappers.models import InvoiceMode

logger = logging.getLogger(__name__)


class SheetConfigResolver:
    """
    Resolves and prepares configuration bundles for specific builders by
    delegating to the dedicated resolvers in the config/resolvers/ subpackage.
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
        
        # Instantiate sub-resolvers
        self._sheet_config = config_loader.get_sheet_config(sheet_name)
        self.bundle_resolver = BundleResolver(self._sheet_config, sheet_name, args, invoice_data)
        
    def get_style_bundle(self) -> Dict[str, Any]:
        return self.bundle_resolver.get_style_bundle()
        
    def get_layout_bundle(self) -> Dict[str, Any]:
        return self.bundle_resolver.get_layout_bundle()
        
    def get_data_bundle(self, table_key: Optional[str] = None) -> Dict[str, Any]:
        return self.bundle_resolver.get_data_bundle(table_key=table_key)
        
    def get_table_data_resolver(self, table_key: Optional[str] = None):
        from ..mappers import TableDataMapper
        return TableDataMapper.create_from_bundles(
            data_config=self.get_data_bundle(table_key=table_key),
            layout_config=self.get_layout_bundle(),
            mode=self.mode
        )
        
    def get_table_footer_resolver(self, table_key: Optional[str] = None):
        from ..mappers import TableFooterMapper
        return TableFooterMapper.create_from_bundles(
            data_config=self.get_data_bundle(table_key=table_key),
            mode=self.mode
        )
        
    def get_all_sheet_configs(self) -> Dict[str, Any]:
        return self.config_loader.get_raw_config().get('layout_bundle', {})
        
    def _get_data_source_for_type(self, data_source_type: str) -> Any:
        return get_data_source_for_type(
            data_source_type=data_source_type,
            invoice_data=self.invoice_data,
            sheet_name=self.sheet_name
        )

