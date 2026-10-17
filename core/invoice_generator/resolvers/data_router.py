import logging
from collections.abc import Mapping
from typing import Any, Dict, Optional, Union
from core.models import InvoiceDocument

logger = logging.getLogger(__name__)

def get_data_source_for_type(
    data_source_type: str, 
    invoice_data: Optional[Union[Dict[str, Any], InvoiceDocument, Mapping]], 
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

    doc = invoice_data if isinstance(invoice_data, InvoiceDocument) else InvoiceDocument.from_payload(invoice_data)

    if data_source_type in ['processed_tables_multi', 'processed_tables', 'detail_packing_list']:
        return doc.tables

    if data_source_type in ['summary_packing_list', 'manifest_by_pallet_per_po']:
        return doc.get_single_table("per_po")

    try:
        return doc.get_single_table(data_source_type)
    except Exception:
        logger.warning(f"Resolver: Data source '{data_source_type}' not found for sheet '{sheet_name}'.")
        return {}
