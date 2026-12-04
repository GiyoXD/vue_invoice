import logging
from typing import Any, Dict, List, Optional, Tuple

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from core.invoice_generator.builders.image_injector import ImageInjector
from core.invoice_generator.builders.summary import SummaryBuilder
from core.invoice_generator.builders.table import TableBuilder, TableFooterBuilder
from core.invoice_generator.builders.table.builder import TableBuilderConfig
from core.invoice_generator.builders.table.table_grid import TableGrid
from core.invoice_generator.builders.template_restorer import TemplateRestorer
from core.invoice_generator.loaders.data_selector import (
    MULTI_TABLE_SOURCES,
    resolve_sheet_data_source_type,
    select_sheet_data,
    slice_table_data,
)
from core.invoice_generator.mappers import (
    TableBinding,
    TableDataMapper,
    build_flat_footer_payload,
    build_summary_payload,
)
from core.invoice_generator.mappers.models import InvoiceMode
from core.invoice_generator.mappers.source_normalizer import normalize_source_to_rows
from core.invoice_generator.models.config.sheet_layout import (
    ColumnDef,
    FooterConfigModel,
    SheetLayoutModel,
)
from core.invoice_generator.models.config.styling import SheetStylingModel
from core.invoice_generator.models.context import ProcessorContext
from core.invoice_generator.models.footer import FooterData
from core.invoice_generator.models.sheet_state import SheetLayoutState
from core.invoice_generator.utils.row_merges import apply_vertical_merges
from core.models import InvoiceDocument
from core.system_config import ConfigurationError

logger = logging.getLogger(__name__)


class SheetProcessor:
    """
    Processes a single worksheet in an invoice workbook (single-table or multi-table).
    Parses layout and styling models once at construction and orchestrates table
    building, grand totals, page summaries, template restoration, and image injection.
    """

    def __init__(self, ctx: ProcessorContext):
        self.output_worksheet: Worksheet = ctx.worksheet
        self.sheet_name: str = ctx.sheet_name
        self.sheet_config: Dict[str, Any] = ctx.sheet_config
        self.invoice_data: InvoiceDocument = ctx.invoice_data
        self.mode: InvoiceMode = ctx.mode

        self.data_source_type: str = resolve_sheet_data_source_type(
            ctx.data_source_type,
            self.mode.invoice_format,
        )
        self.is_multi_table: bool = self.data_source_type in MULTI_TABLE_SOURCES

        self.sheet_layout: SheetLayoutModel = SheetLayoutModel.model_validate(
            self.sheet_config.get("layout_config", {})
        )
        self.sheet_styling: SheetStylingModel = SheetStylingModel.model_validate(
            self.sheet_config.get("styling_config", {})
        )

        if self.mode.DAF_mode and "col_unit_price" in self.sheet_styling.columns:
            self.sheet_styling.columns["col_unit_price"].format = "#,##0.0000000"

        self.header_row: int = self.sheet_layout.structure.header_row
        if self.header_row is None:
            raise ConfigurationError(
                f"CRITICAL: No 'header_row' found in configuration for sheet '{self.sheet_name}'."
            )

        self.sheet_layout.apply_column_layout(
            DAF_mode=self.mode.DAF_mode,
            custom_mode=self.mode.custom_mode,
        )

        self.layout_state: SheetLayoutState = SheetLayoutState()
        self.layout_state.ws = self.output_worksheet
        self.layout_state.column_mapping = self.sheet_layout.column_mapping
        self.layout_state.advance_to(self.header_row)

        self.template_restorer: Optional[TemplateRestorer] = (
            TemplateRestorer(ctx.template_layout) if ctx.template_layout else None
        )

    def process(self) -> bool:
        """Executes end-to-end processing for this worksheet."""
        if not self.template_restorer:
            logger.error(f"No template state found for sheet '{self.sheet_name}'")
            return False

        table_keys: List[Optional[str]]
        if self.is_multi_table:
            all_tables = select_sheet_data(
                self.data_source_type,
                self.invoice_data,
                self.sheet_name,
            )
            if not all_tables or not isinstance(all_tables, list):
                logger.warning(
                    f"'processed_tables_data' not found/valid or is not a list. Skipping '{self.sheet_name}'"
                )
                return True
            table_keys = [str(i) for i in range(len(all_tables))]
        else:
            table_keys = [None]

        self._restore_template_header()

        current_row = self.header_row
        all_footer_ranges: List[Tuple[int, int]] = []
        last_builder: Optional[TableBuilder] = None

        for i, table_key in enumerate(table_keys):
            is_last_table = i == len(table_keys) - 1
            table_builder = self._build_table(table_key=table_key)
            last_builder = table_builder

            next_row = table_builder.next_row_after_footer
            if self.is_multi_table:
                footer_row = next_row - 1
                if footer_row > 0:
                    all_footer_ranges.append((footer_row, footer_row))
                if not is_last_table:
                    next_row += 1

            self.layout_state.advance_to(next_row)
            current_row = self.layout_state.next_free_row

        if self.is_multi_table and len(table_keys) > 1 and last_builder:
            current_row = self._build_grand_total_row(
                current_row=current_row,
                all_data_ranges=all_footer_ranges,
                last_grid=last_builder.grid,
            )

        if last_builder:
            self._finalize_sheet(
                last_grid=last_builder.grid,
                footer_data=last_builder.footer_data,
                current_row=current_row,
            )

        logger.debug(f"Successfully processed sheet '{self.sheet_name}'")
        return True

    def _build_table(self, table_key: Optional[str] = None) -> TableBuilder:
        """Maps table rows, applies vertical merges, and executes TableBuilder."""
        raw_layout = self.sheet_config.get("layout_config", {})
        raw_data_flow = raw_layout.get("data_flow") if isinstance(raw_layout, dict) else None
        if not isinstance(raw_data_flow, dict):
            raise ConfigurationError(
                f"CRITICAL: 'data_flow' is missing or not a dictionary in layout configuration for sheet '{self.sheet_name}'."
            )
        if not isinstance(raw_data_flow.get("mappings"), dict):
            raise ConfigurationError(
                f"CRITICAL: 'mappings' is missing or not a dictionary in layout_config.data_flow for sheet '{self.sheet_name}'."
            )

        raw_source = slice_table_data(
            select_sheet_data(self.data_source_type, self.invoice_data, self.sheet_name),
            table_key,
        )

        binding = TableBinding(
            data=normalize_source_to_rows(raw_source),
            mapping_rules=self.sheet_layout.data_flow.to_mapping_dicts(),
            sheet_layout=self.sheet_layout,
            static_payload=dict(self.sheet_layout.static_payload),
            footer_data=self.invoice_data.footer_data.model_dump(),
            mode=self.mode,
            table_key=table_key,
        )
        resolved_data = TableDataMapper(binding=binding).map()
        resolved_data.data_rows = apply_vertical_merges(resolved_data.data_rows)

        config = TableBuilderConfig(
            worksheet=self.output_worksheet,
            sheet_styling=self.sheet_styling,
            sheet_layout=self.sheet_layout,
            resolved_data=resolved_data,
        )
        table_builder = TableBuilder(config=config)
        table_builder.build(
            start_row=self.layout_state.next_free_row,
            layout_state=self.layout_state,
        )
        return table_builder

    def _build_grand_total_row(
        self,
        current_row: int,
        all_data_ranges: List[Tuple[int, int]],
        last_grid: TableGrid,
    ) -> int:
        """Builds the Grand Total row after multiple tables."""
        logger.info("Adding Grand Total Row")

        footer_config = (
            self.sheet_layout.footer.model_copy(deep=True)
            if self.sheet_layout.footer
            else FooterConfigModel()
        )
        footer_config.type = "grand_total"

        footer_data = self.invoice_data.footer_data
        raw_gt = footer_data.grand_total.model_dump()
        gt_payload = build_flat_footer_payload(raw_gt)
        if footer_data.model_extra:
            for k, v in footer_data.model_extra.items():
                if k not in ("grand_total", "table_totals"):
                    gt_payload.setdefault(k, v)
        gt_payload.setdefault("leather_summary", footer_data.leather_summary)

        gt_grid = TableGrid(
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
        footer_builder.build()

        next_row = current_row + gt_grid._cursor_row
        self._commit_row_models(
            gt_grid.get_row_models(),
            start_row=current_row,
            next_row=next_row,
        )
        return next_row

    def _finalize_sheet(
        self,
        last_grid: TableGrid,
        footer_data: Optional[FooterData],
        current_row: int,
    ) -> int:
        """Applies column widths and executes page summary, template footer restoration, and image injection."""
        self._apply_column_widths()

        current_row = self._build_page_summary(
            grid=last_grid,
            footer_data=footer_data,
            current_row=current_row,
        )

        self._restore_template_footer(current_row=current_row)

        max_row, col_let = self.layout_state.get_last_cell()
        injector = ImageInjector(worksheet=self.output_worksheet)
        injector.inject_images(anchor_cell=f"{col_let}{max_row}")

        return current_row

    def _apply_column_widths(self) -> None:
        """Applies configured column widths to the output worksheet."""
        widths: Dict[str, float] = {}

        def extract(cols: List[ColumnDef]) -> None:
            for col in cols:
                if col.id and col.width is not None:
                    widths[col.id] = col.width
                if col.children:
                    extract(col.children)

        extract(self.sheet_layout.structure.columns)
        for col_id, col_idx in self.sheet_layout.column_mapping.items():
            width = widths.get(col_id)
            if width:
                col_letter = get_column_letter(col_idx)
                self.output_worksheet.column_dimensions[col_letter].width = float(width)

    def _build_page_summary(
        self,
        grid: TableGrid,
        footer_data: Optional[FooterData],
        current_row: int,
    ) -> int:
        """Builds page-level summary section (e.g. grand total, weight, leather summary)."""
        if not self.sheet_layout.summary or not self.sheet_layout.summary.rows:
            return current_row

        logger.info(f"[SheetProcessor] Building page-level summary section for '{self.sheet_name}'")
        payload = build_summary_payload(
            invoice_data=self.invoice_data,
            footer_data_model=footer_data,
        )

        summary_builder = SummaryBuilder(
            grid=grid,
            summary_config=self.sheet_layout.summary,
            payload=payload,
        )
        next_row = summary_builder.build()

        summary_models = [
            m for m in grid.get_row_models()
            if getattr(m, "row_idx", grid.start_row_index) >= grid.start_row_index
        ]
        self._commit_row_models(summary_models, start_row=grid.start_row_index, next_row=next_row)
        return next_row

    def _commit_row_models(
        self,
        row_models: List[Any],
        start_row: int,
        next_row: Optional[int] = None,
    ) -> None:
        """Commits generated row models through layout_state."""
        if not row_models:
            return
        self.layout_state.write_row_models(row_models, start_row=start_row)
        if next_row is not None:
            self.layout_state.advance_to(next_row)

    def _restore_template_header(self) -> None:
        """Restores template header elements from row 1 to header_row - 1."""
        if not self.template_restorer:
            return
        logger.debug(f"--- RESTORING TEMPLATE HEADER --- sheet: '{self.sheet_name}'")
        self.template_restorer.restore_header_only(
            target_worksheet=self.output_worksheet,
            mode=self.mode.invoice_format,
            layout_state=self.layout_state,
            column_index_mapping=self.sheet_layout.column_index_mapping,
        )
        logger.debug("Template header restored successfully")

    def _restore_template_footer(self, current_row: int) -> None:
        """Restores template footer elements at the specified start row."""
        if not self.template_restorer:
            logger.debug("Skipping template footer restoration (no template restorer)")
            return

        logger.debug(f"--- RESTORING TEMPLATE FOOTER --- footer_start_row: {current_row}")
        self.template_restorer.restore_footer(
            target_worksheet=self.output_worksheet,
            footer_start_row=current_row,
            mode=self.mode.invoice_format,
            layout_state=self.layout_state,
            column_index_mapping=self.sheet_layout.column_index_mapping,
        )
        logger.debug("Template footer restored successfully")
