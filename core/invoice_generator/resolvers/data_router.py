import logging
from collections.abc import Mapping
from typing import Any, Dict, Optional, Union
from core.models import InvoiceDocument

logger = logging.getLogger(__name__)

def get_data_source_for_type(
    data_source_type: str, 
    invoice_data: Optional[InvoiceDocument], 
    sheet_name: str
) -> Any:
    """
    Extract the appropriate data source from invoice_data based on type.
    
    The data_source_type is expected to be pre-resolved by the config layer
    (e.g. 'daf' when DAF mode is active), so this function
    only performs direct key lookups without mode-flag inspection.
    """
    if not invoice_data:
        return {}

    st = invoice_data.aggregations
    match data_source_type:
        case 'detail_tables' | 'processed_tables_multi' | 'processed_tables' | 'detail_packing_list':
            return invoice_data.detail_tables
        case 'summary_packing_list' | 'manifest_by_pallet_per_po' | 'per_po':
            return st.manifest_by_pallet_per_po
        case 'daf' | 'aggregation_DAF' | 'aggregation_daf':
            return st.daf
        case 'standard':
            return st.standard
        case 'custom':
            return st.custom
        case 'item_merged':
            return st.item_merged
        case _:
            logger.warning(f"Resolver: Data source '{data_source_type}' not found for sheet '{sheet_name}'.")
            return {}
