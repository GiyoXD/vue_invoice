"""
Blueprint Schema - Single Source of Truth for Invoice Generation Business Logic.

Defines rules for:
1. Column Identification (keywords -> column definition)
2. Sheet Classification (name -> data source)
3. Column Formatting (id -> excel number format)
"""

import logging
import re
from dataclasses import dataclass, replace
from types import MappingProxyType
from typing import Any, Dict, FrozenSet, Mapping, Optional, Tuple

from core.utils.loop_profiler import tick

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class ColumnSpec:
    """Defines how a specific column type behaves."""

    id: str                         # Internal System ID (e.g., 'col_qty_pcs')
    keywords: Tuple[str, ...] = ()  # Header keywords for matching (e.g., ('pcs', 'quantity'))
    excel_format: str = "@"         # Default Excel number format (Text)
    width: float = 15.0             # Standard width fallback
    priority: int = 10              # Higher priority matches first (if needed)


class ColumnRegistry:
    """Immutable snapshot of blueprint schema column and sheet classification rules."""

    _BASE_AGGREGATION_SHEETS: FrozenSet[str] = frozenset(
        {"invoice", "inv", "commercial", "contract", "summary_packing_list", "summary packing list"}
    )
    _BASE_PROCESSED_TABLES_SHEETS: FrozenSet[str] = frozenset(
        {"packing list", "packing", "pl", "delivery note", "detail_packing_list", "shipping list"}
    )

    # Global column scan limit to prevent infinite loops on malformed sheets with ghost columns (e.g. 16384)
    MAX_SCAN_COLUMN: int = 50

    # Footer Scanning Bounds (How far above/below the TOTAL row to search for the HS Code)
    FOOTER_HS_SEARCH_WINDOW: int = 50

    _BASE_COLUMNS: Dict[str, ColumnSpec] = {
        "col_static": ColumnSpec(id="col_static", keywords=[], width=24.71),
        "col_po": ColumnSpec(id="col_po", keywords=[], width=28.0),
        "col_item": ColumnSpec(id="col_item", keywords=[], width=22.14),
        "col_desc": ColumnSpec(id="col_desc", keywords=[], width=26.0),
        "col_desc_header": ColumnSpec(id="col_desc_header", keywords=[]),
        "col_leather_type": ColumnSpec(id="col_leather_type", keywords=[], width=20.0),
        "col_qty_header": ColumnSpec(id="col_qty_header", keywords=[]),
        "col_qty_pcs": ColumnSpec(id="col_qty_pcs", keywords=[], excel_format="#,##0"),
        "col_qty_sf": ColumnSpec(id="col_qty_sf", keywords=[], excel_format="#,##0.00"),
        "col_unit_sf": ColumnSpec(id="col_unit_sf", keywords=[], excel_format="#,##0.00"),
        "col_unit_price": ColumnSpec(id="col_unit_price", keywords=[], excel_format="#,##0.00"),
        "col_amount": ColumnSpec(id="col_amount", keywords=[], excel_format="#,##0.00", width=18.0),
        "col_net": ColumnSpec(id="col_net", keywords=[], excel_format="#,##0.00"),
        "col_gross": ColumnSpec(id="col_gross", keywords=[], excel_format="#,##0.00"),
        "col_cbm": ColumnSpec(id="col_cbm", keywords=[], excel_format="0.00"),
        "col_no": ColumnSpec(id="col_no", keywords=[]),
        "col_pallet_count": ColumnSpec(id="col_pallet_count", keywords=[]),
        "col_pallet_no": ColumnSpec(id="col_pallet_no", keywords=[]),
        "col_pallet_id": ColumnSpec(id="col_pallet_id", keywords=[]),
        "col_dc": ColumnSpec(id="col_dc", keywords=[], width=12.0),
        "col_container_no": ColumnSpec(id="col_container_no", keywords=[], width=18.0),
        "col_remarks": ColumnSpec(id="col_remarks", keywords=[], width=20.0),
        "col_sqm": ColumnSpec(id="col_sqm", keywords=[], excel_format="#,##0.00", width=16.0),
        "col_hs_code": ColumnSpec(id="col_hs_code", keywords=[]),
    }

    # Standard Row Heights (Fallback) derived from JF_v2_bundle_config.json
    STANDARD_ROW_HEIGHTS: Dict[str, Dict[str, float]] = {
        "dataset_default": {
            "header": 30.0,
            "data": 27.0,
            "footer": 30.0,
        },
        "aggregation": {
            "header": 35.0,
            "data": 35.0,
            "footer": 35.0,
        },
        "processed_tables_multi": {
            "header": 27.0,
            "data": 27.0,
            "footer": 27.0,
        },
    }

    def __init__(
        self,
        columns: Dict[str, ColumnSpec],
        keyword_index: Dict[str, ColumnSpec],
        aggregation_sheets: FrozenSet[str],
        processed_tables_sheets: FrozenSet[str],
        allowed_search_sheets: FrozenSet[str],
    ) -> None:
        self.columns: Mapping[str, ColumnSpec] = MappingProxyType(columns)
        self._keyword_index: Mapping[str, ColumnSpec] = MappingProxyType(keyword_index)
        self.aggregation_sheets = aggregation_sheets
        self.processed_tables_sheets = processed_tables_sheets
        self.allowed_search_sheets = allowed_search_sheets

    @staticmethod
    def _validate_header_text_mappings(mapping_config: Dict[str, Any]) -> Dict[str, Any]:
        header_mappings = mapping_config.get("header_text_mappings", {})
        if (
            isinstance(header_mappings, dict)
            and "mappings" in header_mappings
            and isinstance(header_mappings["mappings"], dict)
            and "col_id" not in header_mappings["mappings"]
        ):
            raise ValueError(
                "Legacy nested 'mappings' in header_text_mappings. Fail fast: payload must be flat {header: col_id}."
            )
        return header_mappings if isinstance(header_mappings, dict) else {}

    @classmethod
    def from_mapping_config(cls, mapping_config: Optional[Dict[str, Any]] = None) -> "ColumnRegistry":
        """Build a ColumnRegistry instance purely from a mapping_config dictionary."""
        config = mapping_config or {}
        raw_htm = cls._validate_header_text_mappings(config)
        columns: Dict[str, ColumnSpec] = dict(cls._BASE_COLUMNS)

        col_defs = config.get("shipping_header_map") or {}
        if isinstance(col_defs, dict):
            for col_id, props in col_defs.items():
                if not isinstance(props, dict):
                    continue
                keywords = tuple(kw.lower() for kw in props.get("keywords", []))
                excel_format = props.get("format", "@")
                width = float(props.get("width", 15.0))

                if col_id in columns:
                    base = columns[col_id]
                    columns[col_id] = replace(
                        base,
                        keywords=keywords or base.keywords,
                        excel_format=excel_format if excel_format != "@" else base.excel_format,
                        width=width if width != 15.0 else base.width,
                    )
                else:
                    columns[col_id] = ColumnSpec(
                        id=col_id,
                        keywords=keywords,
                        excel_format=excel_format,
                        width=width,
                    )

        for val in raw_htm.values():
            col_id = val.get("col_id") if isinstance(val, dict) else (val if isinstance(val, str) else None)
            if col_id and isinstance(col_id, str):
                col_id = col_id.strip()
                if col_id and not col_id.startswith("col_unknown") and col_id != "col_unknown":
                    if col_id not in columns:
                        columns[col_id] = ColumnSpec(
                            id=col_id,
                            keywords=(),
                            excel_format="@",
                            width=15.0,
                        )

        agg_sheets = frozenset(config.get("aggregation_sheets") or ()) | cls._BASE_AGGREGATION_SHEETS
        proc_sheets = frozenset(config.get("processed_tables_sheets") or ()) | cls._BASE_PROCESSED_TABLES_SHEETS
        allowed_sheets = agg_sheets | proc_sheets

        keyword_index: Dict[str, ColumnSpec] = {}
        for col_def in columns.values():
            for keyword in col_def.keywords:
                if keyword not in keyword_index:
                    keyword_index[keyword] = col_def

        return cls(
            columns=columns,
            keyword_index=keyword_index,
            aggregation_sheets=agg_sheets,
            processed_tables_sheets=proc_sheets,
            allowed_search_sheets=allowed_sheets,
        )

    @classmethod
    def from_db(cls, db=None, overrides: Optional[Dict[str, Any]] = None) -> "ColumnRegistry":
        """Load global mapping config from the database cache and apply optional overrides."""
        if overrides is not None:
            cls._validate_header_text_mappings(overrides)

        from core.database.db_manager import get_global_mapping_config

        base = get_global_mapping_config(db)
        if overrides:
            for key in ("shipping_header_map", "aggregation_sheets", "processed_tables_sheets"):
                if key in overrides and overrides[key] is not None:
                    base[key] = overrides[key]
            raw_override_htm = overrides.get("header_text_mappings")
            if isinstance(raw_override_htm, dict):
                merged_htm = dict(base.get("header_text_mappings") or {})
                merged_htm.update(raw_override_htm)
                base["header_text_mappings"] = merged_htm

        return cls.from_mapping_config(base)

    @classmethod
    def resolve(
        cls,
        mapping_config: Optional[Dict[str, Any]] = None,
        registry: Optional["ColumnRegistry"] = None,
    ) -> "ColumnRegistry":
        """Return an explicit registry or build one from mapping_config / DB cache."""
        if registry is not None:
            return registry
        if mapping_config is not None:
            cls._validate_header_text_mappings(mapping_config)
            if "shipping_header_map" in mapping_config:
                return cls.from_mapping_config(mapping_config)
            return cls.from_db(overrides=mapping_config)
        return cls.from_db()

    def get_column_by_keyword(self, header_text: str) -> Optional[ColumnSpec]:
        """Identify a column definition based on header text using O(1) index lookup."""
        if not header_text:
            return None

        header_lower = header_text.lower().strip()
        result = self._keyword_index.get(header_lower)
        if result:
            tick("schema.get_column_by_keyword", sub="index_hits")
            return result

        tick("schema.get_column_by_keyword", sub="index_misses")

        header_clean = re.sub(r"[^a-z0-9]", "", header_lower)
        if "hs" in header_clean and "code" in header_clean:
            return self.columns.get("col_hs_code")

        return None

    def get_format_for_id(self, col_id: str) -> str:
        """Get the defined Excel format for a column ID."""
        if col_id in self.columns:
            return self.columns[col_id].excel_format
        return "@"
