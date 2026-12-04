import logging
from typing import Any, Dict, Optional, Union
from core.models import InvoiceDocument

logger = logging.getLogger(__name__)

MULTI_TABLE_SOURCES = frozenset({
    "detail_tables",
    "processed_tables_multi",
    "processed_tables",
    "detail_packing_list",
})


def resolve_sheet_data_source_type(
    raw_source: Union[str, Dict[str, str], None],
    mode: str,
) -> str:
    """Resolve the concrete data source key from sheet processing config and invoice format."""
    if isinstance(raw_source, dict):
        return raw_source.get(mode, raw_source.get("standard", "standard"))
    if raw_source == "aggregation" or raw_source is None:
        return mode
    return raw_source


def slice_table_data(data_source: Any, table_key: Optional[str]) -> Any:
    """Select a single table slice from a multi-table list or keyed dict when table_key is set."""
    if not table_key:
        return data_source

    if isinstance(data_source, list):
        try:
            idx = int(table_key)
        except ValueError:
            logger.warning(f"Data selector: Invalid table_key '{table_key}' for list data source.")
            return data_source
        if 0 <= idx < len(data_source):
            return data_source[idx]
        logger.warning(f"Data selector: table_key '{table_key}' is out of bounds for list data source.")
        return []

    if isinstance(data_source, dict) and any(str(k).isdigit() for k in data_source.keys()):
        return data_source.get(str(table_key), {})

    return data_source


def select_sheet_data(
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

    if data_source_type in MULTI_TABLE_SOURCES:
        return invoice_data.detail_tables

    st = invoice_data.aggregations
    match data_source_type:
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
