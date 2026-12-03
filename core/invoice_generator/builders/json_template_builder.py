import logging
from typing import List, Dict, Any, Optional
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.utils import get_column_letter
from core.models.template_document import TemplateLayout
from core.models.cell import UnitRow, UnitCell, TemplateMerge
from core.invoice_generator.utils.cell_converter import apply_cell_style
from core.invoice_generator.utils.formula_formatter import shift_formula_coordinates

logger = logging.getLogger(__name__)


def _max_row_offset(rows: List[UnitRow]) -> int:
    """Return the furthest relative row index reached by any row or merged cell, or -1 if empty."""
    return max(
        (r.relative_index + max((c.merge.row_span - 1 for c in r.cells if c.merge), default=0) for r in rows),
        default=-1,
    )


class JsonTemplateStateBuilder:
    """
    Reconstructs Excel template state (headers, footers, styles, merges, dimensions)
    from a parsed TemplateLayout model onto an OpenPyXL worksheet.
    """

    def __init__(self, sheet_layout: TemplateLayout):
        self.layout_obj: TemplateLayout = sheet_layout

    @property
    def header_end_row(self) -> int:
        return _max_row_offset(self.layout_obj.header_rows) + 1

    # --- Core Restoration Logic ---

    def restore_rows(self, ws: Worksheet, rows: List[UnitRow],
                     start_row: int, mode: str = "standard",
                     layout_state: Optional[Any] = None,
                     row_offset: int = 0,
                     original_footer_start: int = 0,
                     header_end_row: int = 0):
        """
        Unified restoration: writes a list of UnitRow model objects to a worksheet.
        
        Works for both header and footer — the caller decides what rows and where.
        Iterates model objects directly (UnitRow → UnitCell → CellStyle/TemplateMerge),
        no intermediate dictionaries.
        
        Args:
            ws: Target worksheet to write onto.
            rows: List of UnitRow model objects (from layout_obj.header_rows or footer_rows).
            start_row: The worksheet row to map relative_index=0 onto.
            mode: Generation mode for resolving mode-dependent values ('standard', 'daf', 'custom').
            layout_state: Optional layout state tracking occupied/merged cells.
            row_offset: Number of rows shifted due to data expansion.
            original_footer_start: Original footer starting row in template.
            header_end_row: Ending row of header in template.
        """
        for row in rows:
            actual_row = start_row + row.relative_index
            
            # Row height
            if row.height is not None:
                ws.row_dimensions[actual_row].height = row.height
            
            # Cells
            for cell in row.cells:
                col_idx = cell.col_index
                if layout_state and hasattr(layout_state, "record_restored_cell"):
                    layout_state.record_restored_cell(actual_row, col_idx)
                target = ws.cell(row=actual_row, column=col_idx)
                
                # Value (with mode resolution)
                if cell.value is not None:
                    resolved = self._resolve_mode_value(cell.value, mode)
                    if resolved is not None:
                        if isinstance(resolved, str) and resolved.startswith('=') and row_offset != 0:
                            target.value = shift_formula_coordinates(
                                resolved,
                                row_offset=row_offset,
                                header_end_row=header_end_row,
                                original_footer_start_row=original_footer_start
                            )
                        else:
                            target.value = resolved
                
                # Style
                if cell.style:
                    apply_cell_style(target, cell.style)
                
                # Merge
                if cell.merge:
                    merge_range_str = (
                        f"{get_column_letter(cell.merge.min_col)}{actual_row}:"
                        f"{get_column_letter(cell.merge.max_col)}"
                        f"{actual_row + cell.merge.row_span - 1}"
                    )
                    
                    if layout_state:
                        # Register in coordinator to track occupied and merged cells
                        end_row_merge = actual_row + cell.merge.row_span - 1
                        merged = layout_state.merge_cells(
                            start_row=actual_row,
                            start_col_id_or_idx=cell.merge.min_col,
                            end_row=end_row_merge,
                            end_col_id_or_idx=cell.merge.max_col
                        )
                        if not merged:
                            raise RuntimeError(
                                f"[JsonTemplateStateBuilder] Merge blocked/failed for {merge_range_str} on '{ws.title}'."
                            )
                        if hasattr(layout_state, "record_restored_cell"):
                            layout_state.record_restored_cell(end_row_merge, cell.merge.max_col)
                    else:
                        # Fallback to direct merge without coordinator tracking
                        # Check if cells are already merged to prevent ValueError
                        from openpyxl.utils import range_boundaries
                        min_col, min_row, max_col, max_row = range_boundaries(merge_range_str)
                        
                        overlap = False
                        for existing_range in ws.merged_cells.ranges:
                            # Check intersection
                            if (min_row <= existing_range.max_row and max_row >= existing_range.min_row and
                                min_col <= existing_range.max_col and max_col >= existing_range.min_col):
                                overlap = True
                                break
                                
                        if overlap:
                            raise RuntimeError(f"[JsonTemplateStateBuilder] Overlapping merge conflict for {merge_range_str} on '{ws.title}'.")
                        ws.merge_cells(merge_range_str)

    # --- Public API (thin wrappers) ---

    def restore_header_only(
        self,
        target_worksheet: Worksheet,
        mode: str = "standard",
        layout_state: Optional[Any] = None,
        column_index_mapping: Optional[Dict[int, Optional[int]]] = None,
    ):
        """Restores ONLY the header to a worksheet."""
        logger.debug(f"[JsonTemplateStateBuilder] Restoring Header to '{target_worksheet.title}' (mode={mode})")

        rows = self.layout_obj.header_rows
        if column_index_mapping:
            rows = translate_template_rows(rows, column_index_mapping)

        self.restore_rows(target_worksheet, rows, start_row=1, mode=mode, layout_state=layout_state)

    def restore_footer(
        self,
        target_worksheet: Worksheet,
        footer_start_row: int,
        mode: str = "standard",
        layout_state: Optional[Any] = None,
        column_index_mapping: Optional[Dict[int, Optional[int]]] = None,
    ):
        """Restores the template footer content at a specific starting row."""
        logger.debug(f"[JsonTemplateStateBuilder] Restoring Footer to '{target_worksheet.title}' at row {footer_start_row} (mode={mode})")

        if not self.layout_obj.footer_rows:
            logger.warning(f"[JsonTemplateStateBuilder] Template footer rows is empty for '{target_worksheet.title}'.")
            return

        rows = self.layout_obj.footer_rows
        if column_index_mapping:
            rows = translate_template_rows(rows, column_index_mapping)

        row_offset = 0
        orig_start = self.layout_obj.original_footer_start_row
        header_end = self.header_end_row
        if orig_start and orig_start > 0 and footer_start_row > 0:
            row_offset = footer_start_row - orig_start

        self.restore_rows(
            target_worksheet,
            rows,
            start_row=footer_start_row,
            mode=mode,
            layout_state=layout_state,
            row_offset=row_offset,
            original_footer_start=orig_start or 0,
            header_end_row=header_end if header_end and header_end > 0 else 0
        )

        if rows and layout_state:
            end_row = footer_start_row + _max_row_offset(rows)
            if hasattr(layout_state, "template_footer_range"):
                layout_state.template_footer_range = (footer_start_row, end_row)
            if hasattr(layout_state, "advance_to"):
                layout_state.advance_to(end_row + 1)

    # --- Value Resolution ---

    @staticmethod
    def _resolve_mode_value(raw_value, mode: str = "standard"):
        """
        Resolves a cell value that may be mode-dependent.
        
        Resolution priority (highest to lowest):
            1. Exact mode-specific override (e.g., 'daf' key when mode='daf')
            2. 'standard' — the UNIVERSAL base value that applies to ALL modes
            3. 'default' — the original/fallback value
        
        This means 'standard' is NOT mode-specific; it acts as a universal
        override that applies to standard, custom, DAF, and any future mode.
        Only a mode-specific key (e.g., 'daf') can take priority over it.
        
        Args:
            raw_value: The raw value from header_content (str, number, or dict).
            mode: The active generation mode ('standard', 'daf', 'custom').
        
        Returns:
            The resolved scalar value.
        """
        if isinstance(raw_value, dict):
            # 1. Exact mode-specific override (e.g., 'daf' key when mode='daf')
            #    This does NOT match 'standard' key when mode='standard' — that's
            #    handled by step 2 as the universal base.
            if mode != "standard" and mode in raw_value:
                return raw_value[mode]
            
            # 2. 'standard' = universal base value (applies to ALL modes)
            if "standard" in raw_value:
                return raw_value["standard"]
                
            # 3. 'default' fallback (original template value).
            # Return None if no 'default' key — means "no override for this mode,
            # keep whatever the template had." Do NOT leak another mode's value (e.g.
            # a daf-only dict must not apply its value when mode='standard').
            return raw_value.get('default', None)
            
        return raw_value


def translate_template_rows(rows: List[UnitRow], column_mapping: Dict[int, Optional[int]]) -> List[UnitRow]:
    """
    Translates template UnitRow cells' col_index using the template-to-physical column mapping.
    Filters out cells that map to None (hidden columns) and updates merge ranges.
    """
    if not column_mapping:
        return rows
        
    translated_rows = []
    for row in rows:
        translated_cells = []
        covered_template_cols = set()
        
        for cell in row.cells:
            if cell.col_index in covered_template_cols:
                continue
                
            if cell.merge:
                # Mark all subsequent columns in the template merge range as covered
                for col in range(cell.merge.min_col + 1, cell.merge.max_col + 1):
                    covered_template_cols.add(col)
            
            # Resolve target physical column
            target_col = column_mapping.get(cell.col_index, cell.col_index)
            
            # If the cell has a merge, check if we need to shift the cell to the first visible column
            translated_merge = None
            if cell.merge:
                # Find first and last visible columns in the merge range
                first_visible_col = None
                for col in range(cell.merge.min_col, cell.merge.max_col + 1):
                    resolved = column_mapping.get(col, col)
                    if resolved is not None:
                        first_visible_col = resolved
                        break
                
                last_visible_col = None
                for col in range(cell.merge.max_col, cell.merge.min_col - 1, -1):
                    resolved = column_mapping.get(col, col)
                    if resolved is not None:
                        last_visible_col = resolved
                        break
                
                if first_visible_col is not None and last_visible_col is not None and last_visible_col >= first_visible_col:
                    target_col = first_visible_col
                    if last_visible_col > first_visible_col or cell.merge.row_span > 1:
                        translated_merge = TemplateMerge(
                            min_col=first_visible_col,
                            max_col=last_visible_col,
                            row_span=cell.merge.row_span,
                            value=cell.merge.value
                        )
            
            if target_col is None:
                # Column is hidden in this mode and does not merge into any visible column
                continue
            
            translated_cell = UnitCell(
                col_index=target_col,
                value=cell.value,
                style=cell.style,
                merge=translated_merge
            )
            translated_cells.append(translated_cell)
            
        translated_rows.append(UnitRow(
            relative_index=row.relative_index,
            height=row.height,
            cells=translated_cells
        ))
    return translated_rows
