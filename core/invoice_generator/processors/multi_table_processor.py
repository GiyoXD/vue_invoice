# invoice_generator/processors/multi_table_processor.py
import logging
from typing import Any, List, Optional, Tuple

from .base_processor import SheetProcessor
from ..builders.table import TableFooterBuilder
from ..builders.table.table_grid import Grid
from ..mappers import resolve_flat_footer_payload
from ..models.config.layout import FooterConfigModel
from ..utils.cell_converter import write_models_to_worksheet

logger = logging.getLogger(__name__)


class MultiTableProcessor(SheetProcessor):
    """
    Processes a worksheet containing multiple repeating blocks of tables (e.g. packing list).
    Delegates table building, state tracking, and sheet finalization to SheetProcessor.
    """

    def process(self) -> bool:
        """Executes processing for a multi-table sheet."""
        logger.debug(f"Processing sheet '{self.sheet_name}' as multi-table/packing list")

        if not self.template_state_builder:
            logger.error(f"No template state found for sheet '{self.sheet_name}'")
            return False

        all_tables_data, table_keys = self._resolve_all_tables_data()
        if not all_tables_data:
            return True

        self._restore_template_header()

        current_row = self.header_row
        all_footer_ranges: List[Tuple[int, int]] = []
        last_grid: Optional[Grid] = None

        for i, table_key in enumerate(table_keys):
            is_last_table = (i == len(table_keys) - 1)

            logger.debug(f"Processing table '{table_key}' ({i+1}/{len(table_keys)})")

            layout_builder = self._build_table_layout(table_key=table_key)
            if not layout_builder or not layout_builder.grid:
                return False

            footer_row = layout_builder.next_row_after_footer - 1
            if footer_row > 0:
                all_footer_ranges.append((footer_row, footer_row))

            next_row = layout_builder.next_row_after_footer
            if not is_last_table:
                next_row += 1

            self.layout_state.advance_to(next_row)
            current_row = self.layout_state.next_free_row
            last_grid = layout_builder.grid

        if len(table_keys) > 1 and last_grid:
            current_row = self._build_grand_total_row(
                current_row=current_row,
                all_data_ranges=all_footer_ranges,
                last_grid=last_grid,
            )

        if last_grid:
            self._finalize_sheet(last_grid=last_grid, current_row=current_row)

        logger.debug(f"Successfully processed {len(table_keys)} tables for sheet '{self.sheet_name}'.")
        return True

    def _resolve_all_tables_data(self) -> Tuple[Optional[List[Any]], List[str]]:
        """Resolves all tables data using the processor's resolver."""
        all_tables_data = self.resolver._get_data_source_for_type("processed_tables_multi")
        if not all_tables_data or not isinstance(all_tables_data, list):
            logger.warning(f"'processed_tables_data' not found/valid or is not a list. Skipping '{self.sheet_name}'")
            return None, []

        table_keys = [str(i) for i in range(len(all_tables_data))]
        logger.debug(f"Found {len(table_keys)} tables to process")
        return all_tables_data, table_keys

    def _build_grand_total_row(self, current_row: int, all_data_ranges: List[Tuple[int, int]], last_grid: Grid) -> int:
        """Builds the Grand Total row after all tables."""
        logger.info("Adding Grand Total Row")

        raw_footer = self.sheet_config.get("layout_config", {}).get("footer", {})
        footer_config = FooterConfigModel.model_validate(raw_footer) if raw_footer else FooterConfigModel()
        footer_config.type = "grand_total"

        footer_data = self.invoice_data.footer_data
        raw_gt = footer_data.grand_total.model_dump()
        gt_payload = resolve_flat_footer_payload(raw_gt)
        if footer_data.model_extra:
            for k, v in footer_data.model_extra.items():
                if k not in ("grand_total", "table_totals"):
                    gt_payload.setdefault(k, v)
        gt_payload.setdefault("leather_summary", footer_data.leather_summary)

        gt_grid = Grid(
            column_mapping=last_grid.column_mapping,
            style_registry=last_grid.style_registry,
            column_colspan=last_grid.column_colspan,
            dimension_registry=last_grid.dimension_registry,
        )
        gt_grid.set_start_row(current_row)

        footer_builder = TableFooterBuilder(
            grid=gt_grid,
            footer_config=footer_config,
            payload=gt_payload,
            sum_ranges=all_data_ranges,
        )

        try:
            footer_builder.build()
        except Exception as e:
            logger.error(f"Failed to build grand total footer: {e}", exc_info=True)
            return current_row

        next_row = current_row + gt_grid._cursor_row
        row_models = gt_grid.get_row_models()
        if row_models:
            write_models_to_worksheet(self.output_worksheet, row_models, start_row=current_row)
            self.layout_state.advance_to(next_row)

        return next_row
