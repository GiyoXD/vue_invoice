import logging
import re
from typing import Dict, List, Any, Optional, Tuple
from collections import Counter
from openpyxl.worksheet.worksheet import Worksheet

from core.blueprint_generator.column_registry import ColumnRegistry
from core.utils.loop_profiler import loop_profiler, tick
from core.blueprint_generator.utils.openpyxl_utils import get_actual_column_width
from .models import ColumnInfo, TableLayout, ZoneBoundaries, FooterInfo
from .boundary_detector import get_cell_value
from core.blueprint_generator.utils.content_extractor import (
    detect_static_description_label,
    extract_static_column_values,
    find_total_label_cell,
    find_pallet_count_column,
    find_footer_hs_code,
    get_cell_merge_colspan,
    _get_cell_value_safe
)

logger = logging.getLogger(__name__)


class _ColumnScanner:
    """Short-lived class that scans columns for a single worksheet, preventing stale state issues."""
    
    def __init__(self, worksheet: Worksheet, header_row: int, data_start_row: int, 
                 mapping_config: Optional[Dict[str, Any]] = None,
                 registry: Optional[ColumnRegistry] = None):
        self.worksheet = worksheet
        self.header_row = header_row
        self.data_start_row = data_start_row
        self.mapping_config = mapping_config
        self.logger = logger

        htm = (self.mapping_config or {}).get('header_text_mappings')
        if isinstance(htm, dict) and "mappings" in htm and isinstance(htm["mappings"], dict) and "col_id" not in htm["mappings"]:
            raise ValueError("Legacy nested 'mappings' in header_text_mappings. Fail fast: payload must be flat {header: col_id}.")
        self.registry = ColumnRegistry.resolve(mapping_config, registry)
        self.header_mappings = htm if isinstance(htm, dict) else {}
        self._normalized_header_mappings = {}
        for k, v in self.header_mappings.items():
            if isinstance(k, str) and v and isinstance(v, (str, dict)):
                norm_k = " ".join(re.sub(r'[\r\n\t]+|(?:\\[rnt])+', ' ', k).split()).lower()
                if norm_k:
                    self._normalized_header_mappings[norm_k] = v

    def _get_merged_header_ranges(self) -> Tuple[List[Any], List[Any]]:
        """Get merged ranges starting at or overlapping the header row."""
        merged_ranges = []
        all_merges_at_header = []
        for merged in self.worksheet.merged_cells.ranges:
            tick("scanner._scan_columns", sub="merge_scan_header")
            if merged.min_row == self.header_row:
                merged_ranges.append(merged)
            tick("scanner._scan_columns", sub="merge_scan_overlap")
            if merged.min_row <= self.header_row <= merged.max_row:
                all_merges_at_header.append(merged)
        return merged_ranges, all_merges_at_header

    def _get_merged_cell_value(self, cell: Any, all_merges_at_header: List[Any]) -> Optional[str]:
        """Get cell value, checking merged ranges if top-left is empty."""
        value = get_cell_value(cell)
        if not value:
            for merged in all_merges_at_header:
                if merged.min_col <= cell.column <= merged.max_col:
                    value = get_cell_value(
                        self.worksheet.cell(row=merged.min_row, column=merged.min_col)
                    )
                    break
        return value

    def _is_true_parent(self, cell: Any, colspan: int) -> bool:
        """Determine if a multi-row header cell is a true parent split into children."""
        if self.data_start_row <= self.header_row + 1:
            return False

        is_full_width_merge = False
        for merged in self.worksheet.merged_cells.ranges:
            tick("scanner._scan_columns", sub="child_merge_scan")
            if merged.min_row == cell.row + 1 and merged.min_col == cell.column and merged.max_col == cell.column + colspan - 1:
                is_full_width_merge = True
                break
                
        if is_full_width_merge:
            return False

        child_cells_with_data = 0
        for col_offset in range(colspan):
            child_cell = cell.offset(row=1, column=col_offset)
            val = get_cell_value(child_cell)
            if val:
                mapped_id = self.determine_column_id(val, child_cell.column)
                if mapped_id and not mapped_id.startswith("col_unknown"):
                    return True
                child_cells_with_data += 1
                
        return child_cells_with_data > 1

    def _detect_split_description_children(self, cell: Any, header_text: str) -> Optional[List[ColumnInfo]]:
        """
        Detect a single-row 2-column Description header above 2 unmerged data columns:
        left matches 'L <text>' and right contains 'LEATHER'.
        Returns [col_desc, col_leather_type] child columns when matched, else None.
        """
        data_row = self.header_row + 1
        col = cell.column

        for merged in self.worksheet.merged_cells.ranges:
            if merged.min_row <= data_row <= merged.max_row and merged.min_col <= col and merged.max_col >= col + 1:
                return None

        left_val = get_cell_value(self.worksheet.cell(row=data_row, column=col))
        right_val = get_cell_value(self.worksheet.cell(row=data_row, column=col + 1))
        if not left_val or not right_val:
            return None

        if not re.match(r"^L\s+\S", str(left_val).strip(), re.IGNORECASE):
            return None
        if "leather" not in str(right_val).lower():
            return None

        return [
            ColumnInfo(
                id="col_desc",
                header=header_text,
                col_index=col,
                width=get_actual_column_width(self.worksheet, col, 1),
                format=self._get_column_format(col, "col_desc"),
            ),
            ColumnInfo(
                id="col_leather_type",
                header="",
                col_index=col + 1,
                width=get_actual_column_width(self.worksheet, col + 1, 1),
                format=self._get_column_format(col + 1, "col_leather_type"),
            ),
        ]

    def _get_column_format(self, col: int, col_id: str) -> str:
        """Determine and return the formatting for the column."""
        # [Smart Feature] Determine format: Check data first, then Rules
        format_str = self.sample_column_format(col)
        if not format_str or format_str == "General":
            format_str = self.determine_format(col_id)
            
        # FORCE text format for identifiers to prevent scientific notation or leading zero loss
        if col_id in ["col_po", "col_item", "col_no", "col_container_no", "col_hs_code", "col_pallet_count", "col_dc"]:
            format_str = "@"
            
        return format_str

    def sample_column_format(self, col: int, max_rows: int = 15) -> Optional[str]:
        """Sample data rows to find the most common number format."""
        formats = []
        rows_to_scan = min(self.data_start_row + 500, self.worksheet.max_row + 1)
        
        data_found_at = None
        
        # Step 1: Find the first row with a numeric value in this column
        for r in range(self.data_start_row, rows_to_scan):
            tick("scanner._sample_column_format", sub="find_numeric_rows")
            cell = self.worksheet.cell(row=r, column=col)
            if cell.value is not None:
                if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                    data_found_at = r
                    break

        if not data_found_at:
             # Fallback
             for r in range(self.data_start_row, min(self.data_start_row + 500, self.worksheet.max_row + 1)):
                 tick("scanner._sample_column_format", sub="fallback_format_rows")
                 cell = self.worksheet.cell(row=r, column=col)
                 if cell.number_format and cell.number_format != 'General':
                     formats.append(cell.number_format)
        else:
             # Step 2
             for r in range(data_found_at, min(data_found_at + max_rows, self.worksheet.max_row + 1)):
                 tick("scanner._sample_column_format", sub="sample_rows")
                 cell = self.worksheet.cell(row=r, column=col)
                 if cell.value is not None and cell.number_format and cell.number_format != 'General':
                     if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                         formats.append(cell.number_format)
        
        if not formats:
            return None
            
        most_common = Counter(formats).most_common(1)
        return most_common[0][0] if most_common else None

    def find_child_columns(self, row: int, start_col: int, span: int) -> List[ColumnInfo]:
        """Find child columns under a parent header."""
        children = []
        for col in range(start_col, start_col + span):
            cell = self.worksheet.cell(row=row, column=col)
            value = get_cell_value(cell)
            if value:
                col_id = self.determine_column_id(value, col)
                
                if not col_id or col_id.startswith("col_unknown"):
                    self.logger.debug(f"Child Column '{value}' at index {col} mapped to unknown.")

                format_str = self._get_column_format(col, col_id)
                    
                child_colspan = 1
                for merged in self.worksheet.merged_cells.ranges:
                    if merged.min_col == col and merged.min_row == row:
                        child_colspan = merged.max_col - merged.min_col + 1
                        break
                        
                width = get_actual_column_width(self.worksheet, col, child_colspan)
                
                children.append(ColumnInfo(
                    id=col_id,
                    header=value,
                    col_index=col,
                    width=width,
                    format=format_str
                ))
        return children

    def determine_column_id(self, header_text: str, col_index: int) -> str:
        """Determine column ID from header text using Config first, then Rules."""
        if not header_text or not isinstance(header_text, str):
            return f"col_unknown_{col_index}"

        header_text_stripped = header_text.strip()
        norm_cell = " ".join(re.sub(r'[\r\n\t]+|(?:\\[rnt])+', ' ', header_text_stripped).split()).lower()
        mapped_val = self.header_mappings.get(header_text_stripped) or self._normalized_header_mappings.get(norm_cell)
        if mapped_val is not None:
            res_id = mapped_val.get("col_id") if isinstance(mapped_val, dict) else mapped_val
            if res_id:
                return str(res_id).strip()

        for mk, mv in self.header_mappings.items():
            if isinstance(mk, str) and mk.strip().lower() == header_text_stripped.lower():
                res_id = mv.get("col_id") if isinstance(mv, dict) else mv
                if res_id:
                    return str(res_id).strip()

        col_def = self.registry.get_column_by_keyword(header_text)
        if col_def:
            return col_def.id

        return f"col_unknown_{col_index}"
    
    def determine_format(self, col_id: str) -> str:
        """Determine number format for column using Rules."""
        return self.registry.get_format_for_id(col_id)


    def _get_cell_span(self, col: int, merged_ranges: List[Any]) -> Tuple[int, int]:
        """Determine colspan and rowspan for the cell at the header row."""
        for merged in merged_ranges:
            if merged.min_col == col and merged.min_row == self.header_row:
                colspan = merged.max_col - merged.min_col + 1
                rowspan = merged.max_row - merged.min_row + 1
                return colspan, rowspan
        return 1, 1

    def _create_column_info(self, cell: Any, value: str, col_id: str, 
                            merged_ranges: List[Any]) -> ColumnInfo:
        """Create and populate a ColumnInfo object for a scanned column."""
        col = cell.column
        colspan, rowspan = self._get_cell_span(col, merged_ranges)
        
        # If it is a true parent header, force its ID to 'col_qty_header' only if any child is a quantity column
        if rowspan == 1 and colspan > 1:
            if self._is_true_parent(cell, colspan):
                is_qty_parent = False
                for col_offset in range(colspan):
                    child_cell = cell.offset(row=1, column=col_offset)
                    val = get_cell_value(child_cell)
                    if val:
                        mapped_id = self.determine_column_id(val, child_cell.column)
                        if mapped_id and mapped_id.startswith("col_qty_"):
                            is_qty_parent = True
                            break
                if is_qty_parent:
                    col_id = "col_qty_header"
        
        width = get_actual_column_width(self.worksheet, col, colspan)
        format_str = self._get_column_format(col, col_id)
        
        alignment = "center"
        if cell.alignment:
            alignment = cell.alignment.horizontal or "center"
        
        wrap_text = cell.alignment.wrap_text if cell.alignment else False
        
        column = ColumnInfo(
            id=col_id,
            header=value,
            col_index=col,
            width=width,
            format=format_str,
            alignment=alignment,
            rowspan=rowspan,
            colspan=colspan,
            wrap_text=wrap_text
        )
        
        if rowspan == 1 and colspan > 1:
            if self._is_true_parent(cell, colspan):
                column.children = self.find_child_columns(self.header_row + 1, col, colspan)
            elif col_id == "col_desc" and colspan == 2 and self.data_start_row == self.header_row + 1:
                split_children = self._detect_split_description_children(cell, value)
                if split_children:
                    column.id = "col_desc_header"
                    column.show_child_headers = False
                    column.children = split_children
                
        return column

    @loop_profiler.watch("scanner._scan_columns")
    def scan(self) -> List[ColumnInfo]:
        """Orchestrate the scanning of columns from the header row."""
        columns = []
        
        merged_ranges, all_merges_at_header = self._get_merged_header_ranges()
        safe_max = min(self.worksheet.max_column, ColumnRegistry.MAX_SCAN_COLUMN) + 1
        
        col_iter = iter(range(1, safe_max))
        for col in col_iter:
            cell = self.worksheet.cell(row=self.header_row, column=col)
            value = self._get_merged_cell_value(cell, all_merges_at_header)
            if not value:
                continue
            
            col_id = self.determine_column_id(value, col)
            if col_id.startswith("col_unknown_") and len(value) > 35:
                self.logger.info(f"    [Leak Filter] Ignored long unmapped text as column header: '{value[:30]}...'")
                continue
                
            column = self._create_column_info(cell, value, col_id, merged_ranges)
            columns.append(column)
            
            if column.colspan > 1:
                for _ in range(column.colspan - 1):
                    next(col_iter, None)
        
        return columns


def scan_columns(worksheet: Worksheet, 
                 header_row: int, 
                 data_start_row: int,
                 mapping_config: Optional[Dict[str, Any]] = None,
                 registry: Optional[ColumnRegistry] = None) -> List[ColumnInfo]:
    """Scan and analyze columns for a worksheet using a short-lived stateful scanner."""
    scanner = _ColumnScanner(worksheet, header_row, data_start_row, mapping_config, registry=registry)
    return scanner.scan()


def find_column_id_by_index(col_index: int, columns: List[ColumnInfo]) -> Optional[str]:
    """
    Map a raw Excel column index (1-based) to its corresponding column ID.
    
    Checks both exact match and colspan range (for merged header columns).
    Returns None if no matching column is found.
    """
    for col in columns:
        if col.col_index == col_index:
            return col.id
        if col.col_index <= col_index < col.col_index + col.colspan:
            return col.id
    logger.warning(f"    ⚠ Column index {col_index} not covered by any detected column. Check template header detection.")
    return None


class TableScanner:
    """Scans the entire table zone (Zone 2): columns, styling, and footer."""

    def scan_table(self, worksheet: Worksheet, boundaries: ZoneBoundaries, 
                   mapping_config: Optional[Dict[str, Any]] = None,
                   skip_desc_scan: bool = False,
                   skip_hs_scan: bool = False, sheet_name: str = "Unknown",
                   registry: Optional[ColumnRegistry] = None) -> TableLayout:
        # 1. Scan columns
        columns = scan_columns(
            worksheet, boundaries.header_row, boundaries.data_start_row, mapping_config, registry=registry
        )
        
        # 2. Extract font info
        active_col_indices = [col.col_index for col in columns] if columns else []
        header_font = self.extract_font_info(
            worksheet, 
            boundaries.header_row, 
            1, 
            active_cols=active_col_indices,
            max_col=boundaries.max_col
        )
        data_font = self.extract_font_info(
            worksheet, 
            boundaries.data_start_row, 
            1, 
            active_cols=active_col_indices,
            max_col=boundaries.max_col,
            skip_merged_from_above=True,
            header_row=boundaries.header_row
        )
        
        # 3. Extract row heights
        row_heights = self.extract_row_heights(worksheet, boundaries.header_row, "dataset_default", boundaries.data_start_row)
        
        # 4. Scan footer
        footer_info = self.scan_footer(
            worksheet, boundaries, columns, 
            mapping_config=mapping_config, skip_hs_scan=skip_hs_scan
        )
        
        # 5. Detect static content hints (description fallback, static lines) from the table
        footer_row = footer_info.row_num if footer_info else None
        static_hints = self.detect_static_content(worksheet, boundaries.header_row, columns, skip_desc_scan, footer_row=footer_row)
        
        has_multi_row = boundaries.data_start_row > boundaries.header_row + 1
        
        return TableLayout(
            header_row=boundaries.header_row,
            data_start_row=boundaries.data_start_row,
            columns=columns,
            header_font=header_font,
            data_font=data_font,
            row_heights=row_heights,
            has_multi_row_header=has_multi_row,
            footer_info=footer_info,
            static_content_hints=static_hints
        )

    @loop_profiler.watch("table_scanner.scan_footer")
    def scan_footer(self, worksheet: Worksheet, boundaries: ZoneBoundaries, 
                    columns: List[ColumnInfo], mapping_config: Optional[Dict[str, Any]] = None, 
                    skip_hs_scan: bool = False) -> Optional[FooterInfo]:
        """
        Analyze the footer structure by extracting cell info at the pre-detected footer row.
        """
        if boundaries.footer_row is None:
            return None
            
        footer_row = boundaries.footer_row
        sheet_name = worksheet.title

        # --- Step 1: Find the TOTAL label cell on the footer row range ---
        footer_end = boundaries.footer_end_row if boundaries.footer_end_row is not None else footer_row
        result = find_total_label_cell(worksheet, footer_row, footer_end, mapping_config, logger, sheet_name)
        if not result:
            found_cell = None
            for col in range(1, boundaries.max_col + 1):
                cell = worksheet.cell(row=footer_row, column=col)
                val = _get_cell_value_safe(worksheet, cell)
                if val and not val.strip().startswith('='):
                    found_cell = cell
                    break
            if not found_cell:
                found_cell = worksheet.cell(row=footer_row, column=1)
            is_exact = False
        else:
            found_cell, is_exact = result

        # --- Step 2: Determine merge colspan at the TOTAL cell ---
        colspan = get_cell_merge_colspan(worksheet, found_cell)

        # --- Step 3: Map TOTAL cell position to column ID ---
        total_col_id = find_column_id_by_index(found_cell.column, columns)
        if not total_col_id:
            logger.warning(f"    ⚠ [{sheet_name}] TOTAL label at column {found_cell.column} could not be mapped to a column ID.")

        # --- Step 4: Find pallet count column across the footer block ---
        pallet_col_id = find_pallet_count_column(worksheet, footer_row, columns, find_column_id_by_index, logger, sheet_name, footer_end_row=boundaries.footer_end_row)

        # --- Step 5: Find HS Code around the footer row ---
        hs_code_text, hs_code_colspan, hs_code_col_idx = None, 1, None
        if not skip_hs_scan:
            hs_start_row = max(boundaries.header_row + 1, footer_row - ColumnRegistry.FOOTER_HS_SEARCH_WINDOW)
            hs_end_row = min(worksheet.max_row, footer_row + ColumnRegistry.FOOTER_HS_SEARCH_WINDOW)
            hs_code_text, hs_code_colspan, hs_code_col_idx = find_footer_hs_code(worksheet, hs_start_row, hs_end_row)

        hs_code_col_id = None
        if hs_code_col_idx:
            hs_code_col_id = find_column_id_by_index(hs_code_col_idx, columns)

        return FooterInfo(
            row_num=footer_row,
            total_text=str(found_cell.value).strip() if found_cell.value is not None else "",
            total_text_col_id=total_col_id,
            merge_curr_colspan=colspan,
            pallet_count_col_id=pallet_col_id,
            has_hs_code=bool(hs_code_text),
            hs_code_text=hs_code_text,
            hs_code_colspan=hs_code_colspan,
            hs_code_col_id=hs_code_col_id,
            is_exact=is_exact
        )

    @loop_profiler.watch("scanner._detect_static_content")
    def detect_static_content(self, worksheet: Worksheet, header_row: int, 
                              columns: List[ColumnInfo], skip_desc_scan: bool = False,
                              footer_row: Optional[int] = None) -> Dict[str, List[str]]:
        """Detect static content patterns in the data area."""
        hints = {}
        
        if not skip_desc_scan:
            desc_fallback = detect_static_description_label(worksheet, header_row, columns)
            if desc_fallback:
                hints["description_fallback"] = desc_fallback
        
        static_lines = extract_static_column_values(worksheet, header_row, columns, footer_row=footer_row)
        if static_lines:
            hints["static_lines"] = static_lines
        
        return hints

    def extract_font_info(self, worksheet: Worksheet, row: int, col: int = 1, max_col: Optional[int] = None, active_cols: Optional[List[int]] = None, skip_merged_from_above: bool = False, header_row: int = 1) -> Dict[str, Any]:
        """Extract font information from a row by majority voting across columns to avoid anomalies."""
        from collections import Counter
        from typing import Optional, List
        
        if active_cols:
            cols_to_scan = active_cols
        else:
            limit_col = max_col if max_col is not None else min(worksheet.max_column, 20)
            cols_to_scan = list(range(1, limit_col + 1))
        
        fonts = []
        for col_idx in cols_to_scan:
            if skip_merged_from_above:
                is_merged = False
                for merged_range in worksheet.merged_cells.ranges:
                    if (merged_range.min_row <= header_row and 
                        merged_range.min_col <= col_idx <= merged_range.max_col and 
                        merged_range.min_row <= row <= merged_range.max_row):
                        is_merged = True
                        break
                if is_merged:
                    continue
            
            cell = worksheet.cell(row=row, column=col_idx)
            font = cell.font
            if font:
                name = font.name or "Calibri"
                size = font.size or 11.0
                bold = font.bold or False
                italic = font.italic or False
                fonts.append((name, size, bold, italic))
                
        if not fonts:
            # Fallback to the specified single column
            cell = worksheet.cell(row=row, column=col)
            font = cell.font
            name = font.name if font and font.name else "Calibri"
            size = font.size if font and font.size else 11.0
            bold = font.bold if font and font.bold else False
            italic = font.italic if font and font.italic else False
            return {
                "name": name,
                "size": size,
                "bold": bold or False,
                "italic": italic or False
            }
            
        counter = Counter(fonts)
        most_common = counter.most_common(1)[0][0]
        return {
            "name": most_common[0],
            "size": most_common[1],
            "bold": most_common[2],
            "italic": most_common[3]
        }

    def extract_row_heights(self, worksheet: Worksheet, header_row: int, 
                            data_source: str = "dataset_default", 
                            data_start_row: int = None) -> Dict[str, float]:
        """Extract row heights using 3-step fallback strategy."""
        if data_start_row is None:
            data_start_row = header_row + 1
        
        def get_height(row_idx: int, standard_key: str) -> float:
            # 1. Explicit
            if row_idx in worksheet.row_dimensions:
                h = worksheet.row_dimensions[row_idx].height
                if h is not None:
                    return float(h)
            
            # 2. Sheet Default (Strict: If 15.0 or None, fail)
            default_h = worksheet.sheet_format.defaultRowHeight
            if default_h is not None and default_h != 15.0:
                 return float(default_h)
                 
            # 3. Failure
            logger.warning(f"Row {row_idx} has no explicit height. Defaulting to 20.0")
            return 20.0

        try:
            header_height = get_height(header_row, "header")
        except ValueError as e:
             logger.warning(f"Header Row {header_row} height detection failed: {e}")
             header_height = 20.0
            
        # Scan next 10 rows for data height (Median)
        heights = []
        for r in range(data_start_row, min(data_start_row + 10, worksheet.max_row + 1)):
            heights.append(get_height(r, "data"))
        
        if heights:
            heights.sort()
            mid = len(heights) // 2
            data_height = heights[mid]
        else:
            data_height = get_height(data_start_row, "data")
            
        return {
            "header": header_height,
            "data": data_height,
            "footer": header_height  # Usually same as header
        }
