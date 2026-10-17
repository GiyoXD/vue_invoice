from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Any, Dict, Iterator, List, Optional, Tuple, Union

from .invoice_row import InvoiceRow

_STANDARD_KEYS: Tuple[str, ...] = (
    "metadata",
    "multi_table",
    "single_table",
    "footer_data",
    "price_adjustment",
    "customer_decimals",
)


@dataclass
class InvoiceMetadata(Mapping):
    """Metadata container for parsed invoice and workbook information."""
    filename: str
    client_prefix: str = ""
    worksheet_name: str = ""
    DAF_compounding_input_mode: str = "custom"
    DAF_chunk_size: int = 15
    DAF_intra_separator: str = " "
    DAF_inter_separator: str = "; "
    timestamp: str = ""
    warnings: List[str] = field(default_factory=list)
    extra: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        """Returns metadata dictionary matching legacy exporter JSON schema."""
        result = {
            "filename": self.filename,
            "workbook_filename": self.filename,
            "client_prefix": self.client_prefix,
            "worksheet_name": self.worksheet_name,
            "DAF_compounding_input_mode": self.DAF_compounding_input_mode,
            "DAF_chunk_size": self.DAF_chunk_size,
            "DAF_intra_separator": self.DAF_intra_separator,
            "DAF_inter_separator": self.DAF_inter_separator,
            "timestamp": self.timestamp,
            "warnings": list(self.warnings),
        }
        result.update(self.extra)
        return result

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "InvoiceMetadata":
        """Constructs InvoiceMetadata from raw dictionary, safely coalescing None values."""
        if isinstance(data, cls):
            return data
        data = data or {}
        filename = data.get("filename") or data.get("workbook_filename") or ""
        client_prefix = data.get("client_prefix") or ""
        worksheet_name = data.get("worksheet_name") or ""
        daf_mode = data.get("DAF_compounding_input_mode") or "custom"
        daf_chunk = data.get("DAF_chunk_size") or 15
        try:
            daf_chunk = int(daf_chunk)
        except (ValueError, TypeError):
            daf_chunk = 15
        daf_intra = data.get("DAF_intra_separator")
        if daf_intra is None:
            daf_intra = " "
        daf_inter = data.get("DAF_inter_separator")
        if daf_inter is None:
            daf_inter = "; "
        timestamp = data.get("timestamp") or ""
        warnings = list(data.get("warnings") or [])

        known = (set(cls.__dataclass_fields__.keys()) - {"extra"}) | {"workbook_filename"}
        extra = {k: v for k, v in data.items() if k not in known and k != "extra"}
        if isinstance(data.get("extra"), dict):
            extra.update(data["extra"])

        return cls(
            filename=filename,
            client_prefix=client_prefix,
            worksheet_name=worksheet_name,
            DAF_compounding_input_mode=daf_mode,
            DAF_chunk_size=daf_chunk,
            DAF_intra_separator=daf_intra,
            DAF_inter_separator=daf_inter,
            timestamp=timestamp,
            warnings=warnings,
            extra=extra,
        )

    def __setitem__(self, key: str, value: Any) -> None:
        if key in self.__dataclass_fields__:
            setattr(self, key, value)
        else:
            self.extra[key] = value

    def __getitem__(self, key: str) -> Any:
        if key == "workbook_filename":
            return self.filename
        if key in self.__dataclass_fields__:
            return getattr(self, key)
        if key in self.extra:
            return self.extra[key]
        raise KeyError(key)

    def __iter__(self) -> Iterator[str]:
        for f in self.__dataclass_fields__:
            if f != "extra":
                yield f
        yield "workbook_filename"
        for k in self.extra:
            if k not in self.__dataclass_fields__ and k != "workbook_filename":
                yield k

    def __len__(self) -> int:
        return len(list(iter(self)))

    def __contains__(self, key: Any) -> bool:
        if not isinstance(key, str):
            return False
        return key == "workbook_filename" or key in self.__dataclass_fields__ or key in self.extra

    def get(self, key: str, default: Any = None) -> Any:
        try:
            return self[key]
        except KeyError:
            return default


@dataclass
class InvoiceDocument(Mapping):
    """
    Canonical in-memory document model representing the complete invoice structure.
    Implements collections.abc.Mapping for transparent dictionary-like backwards compatibility.
    """
    metadata: InvoiceMetadata
    tables: List[List[InvoiceRow]] = field(default_factory=list)
    price_adjustment: List[Any] = field(default_factory=list)
    customer_decimals: Dict[str, int] = field(default_factory=dict)
    _precomputed_single_table: Optional[Dict[str, Any]] = None
    _precomputed_footer_data: Optional[Dict[str, Any]] = None
    extra: Dict[str, Any] = field(default_factory=dict)
    _cached_single_table: Optional[Dict[str, Any]] = field(default=None, init=False, repr=False, compare=False)
    _cached_footers: Optional[Dict[str, Any]] = field(default=None, init=False, repr=False, compare=False)

    def invalidate_caches(self) -> None:
        """Clears all precomputed and cached single-table and footer data to force fresh computation from base_rows."""
        self._precomputed_single_table = None
        self._precomputed_footer_data = None
        self._cached_single_table = None
        self._cached_footers = None

    @property
    def base_rows(self) -> List[InvoiceRow]:
        """Flattened list of all rows across all tables."""
        return [row for table in self.tables for row in table]

    def _compute_single_table_all(self) -> Dict[str, Any]:
        """Dynamically computes all single table modes from base_rows."""
        from core.data_parser.data_processor import build_single_table

        chunk_size = self.metadata.DAF_chunk_size if self.metadata else 15
        item_sep = self.metadata.DAF_intra_separator if self.metadata else " "
        line_sep = self.metadata.DAF_inter_separator if self.metadata else "; "

        return build_single_table(
            data=self.base_rows,
            decimals_map=self.customer_decimals,
            chunk_size=chunk_size,
            item_separator=item_sep,
            line_separator=line_sep,
        )

    def _get_all_single_tables(self) -> Dict[str, Any]:
        """Returns or computes the dictionary of all single table modes."""
        if self._precomputed_single_table is not None:
            return self._precomputed_single_table

        if self._cached_single_table is None:
            self._cached_single_table = self._compute_single_table_all()
        return self._cached_single_table

    def get_single_table(self, mode: str = "standard") -> List[Any]:
        """
        Lazily computes single table using core.data_processor if not precomputed or cached.
        Modes supported: standard, custom, item_merged, daf, per_po.
        If _precomputed_single_table is present but lacks the requested mode, falls back
        to computing it dynamically from base_rows.
        """
        mode_lower = mode.lower()
        valid_modes = {"standard", "custom", "item_merged", "daf", "per_po", "manifest_by_pallet_per_po"}
        if mode_lower not in valid_modes:
            raise ValueError(
                f"Unsupported single table mode: '{mode}'. Supported modes are: "
                "standard, custom, item_merged, daf, per_po."
            )

        if self._precomputed_single_table is not None:
            if mode_lower in ("per_po", "manifest_by_pallet_per_po"):
                res = (
                    self._precomputed_single_table.get("manifest_by_pallet_per_po")
                    or self._precomputed_single_table.get("per_po")
                )
                if res is not None:
                    return res
            elif mode_lower in self._precomputed_single_table:
                return self._precomputed_single_table[mode_lower]

        if self._cached_single_table is None:
            self._cached_single_table = self._compute_single_table_all()

        if mode_lower in ("per_po", "manifest_by_pallet_per_po"):
            return self._cached_single_table.get("manifest_by_pallet_per_po") or self._cached_single_table.get("per_po", [])
        return self._cached_single_table.get(mode_lower, [])

    @property
    def footers(self) -> Dict[str, Any]:
        """
        Lazily computes footers (table_footer_data, grand_total_footer, leather_summary)
        using calculate_all_footers if not precomputed or cached.
        """
        if self._precomputed_footer_data is not None:
            res = dict(self._precomputed_footer_data)
            if "table_totals" in res and "table_footer_data" not in res:
                res["table_footer_data"] = res["table_totals"]
            if "grand_total" in res and "grand_total_footer" not in res:
                res["grand_total_footer"] = res["grand_total"]
            if "table_footer_data" in res and "table_totals" not in res:
                res["table_totals"] = res["table_footer_data"]
            if "grand_total_footer" in res and "grand_total" not in res:
                res["grand_total"] = res["grand_total_footer"]
            return res

        if self._cached_footers is None:
            from core.data_parser.data_processor import calculate_all_footers

            per_po = self.get_single_table("per_po")
            res = calculate_all_footers(
                processed_tables=self.tables,
                merged_processed_data=self.base_rows,
                normal_aggregate_per_po=per_po,
                decimals_map=self.customer_decimals,
            )
            res["table_totals"] = res["table_footer_data"]
            res["grand_total"] = res["grand_total_footer"]
            self._cached_footers = res
        return self._cached_footers

    # Mapping interface implementation
    def __getitem__(self, key: str) -> Any:
        if key == "metadata":
            return self.metadata
        if key in ("multi_table", "tables"):
            return self.tables
        if key == "single_table":
            return self._get_all_single_tables()
        if key == "footer_data":
            from core.data_parser.data_processor import format_footer_payload
            return format_footer_payload(self.footers)
        if key == "price_adjustment":
            return self.price_adjustment
        if key == "customer_decimals":
            return self.customer_decimals
        if key in self.extra:
            return self.extra[key]
        raise KeyError(key)

    def __iter__(self) -> Iterator[str]:
        yield from _STANDARD_KEYS
        for k in self.extra:
            if k not in _STANDARD_KEYS and k != "tables":
                yield k

    def __len__(self) -> int:
        extra_count = sum(1 for k in self.extra if k not in _STANDARD_KEYS and k != "tables")
        return len(_STANDARD_KEYS) + extra_count

    def __contains__(self, key: Any) -> bool:
        if not isinstance(key, str):
            return False
        if key in _STANDARD_KEYS or key == "tables":
            return True
        return key in self.extra

    def get(self, key: str, default: Any = None) -> Any:
        try:
            return self[key]
        except KeyError:
            return default

    def to_dict(self) -> Dict[str, Any]:
        """Returns full dict matching legacy exporter final_json_structure."""
        from core.data_parser.data_processor import format_footer_payload

        serialized_tables = [
            [r.to_dict() if isinstance(r, InvoiceRow) else dict(r) for r in table]
            for table in self.tables
        ]

        single_table_dict = self._get_all_single_tables()
        serialized_single = dict(single_table_dict)
        if "manifest_by_pallet_per_po" not in serialized_single and "per_po" in serialized_single:
            serialized_single["manifest_by_pallet_per_po"] = serialized_single["per_po"]

        formatted_footer = format_footer_payload(self.footers)

        result = {
            "metadata": self.metadata.to_dict(),
            "price_adjustment": list(self.price_adjustment),
            "multi_table": serialized_tables,
            "footer_data": formatted_footer,
            "single_table": serialized_single,
            "customer_decimals": dict(self.customer_decimals),
        }

        for k, v in self.extra.items():
            if k not in result:
                result[k] = v

        return result

    @classmethod
    def from_payload(cls, data: Dict[str, Any]) -> "InvoiceDocument":
        """Reconstructs InvoiceDocument from existing JSON/dict, parsing rows into InvoiceRow."""
        data = data or {}

        meta_data = data.get("metadata")
        if isinstance(meta_data, InvoiceMetadata):
            metadata = meta_data
        elif isinstance(meta_data, dict):
            metadata = InvoiceMetadata.from_dict(meta_data)
        else:
            metadata = InvoiceMetadata(filename="")

        raw_tables = data.get("multi_table") or data.get("tables") or []

        parsed_tables: List[List[InvoiceRow]] = []
        for table in raw_tables:
            if isinstance(table, list):
                parsed_table: List[InvoiceRow] = []
                for row in table:
                    if isinstance(row, InvoiceRow):
                        parsed_table.append(row)
                    elif isinstance(row, dict):
                        parsed_table.append(InvoiceRow.from_raw_dict(row))
                    else:
                        parsed_table.append(row)
                parsed_tables.append(parsed_table)

        price_adj = list(data.get("price_adjustment") or [])

        cust_dec = data.get("customer_decimals")
        if cust_dec is None:
            if metadata.filename:
                try:
                    from core.data_parser.config import resolve_customer_decimals
                    cust_dec = resolve_customer_decimals(metadata.filename)
                except Exception:
                    cust_dec = {}
            else:
                cust_dec = {}
        cust_dec = dict(cust_dec or {})

        precomputed_single = data.get("single_table")
        precomputed_footer = data.get("footer_data")

        known_keys = {
            "metadata", "multi_table", "tables", "single_table",
            "footer_data", "price_adjustment", "customer_decimals"
        }
        extra = {k: v for k, v in data.items() if k not in known_keys}

        return cls(
            metadata=metadata,
            tables=parsed_tables,
            price_adjustment=price_adj,
            customer_decimals=cust_dec,
            _precomputed_single_table=precomputed_single,
            _precomputed_footer_data=precomputed_footer,
            extra=extra,
        )
