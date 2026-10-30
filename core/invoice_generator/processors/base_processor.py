import copy
import logging
from abc import ABC, abstractmethod
from typing import Any, Dict, List, Optional

from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from core.models import InvoiceDocument
from core.system_config import ConfigurationError
from core.invoice_generator.models.context import ProcessorContext
from core.invoice_generator.models.layout import SheetLayoutState
from core.invoice_generator.models.config.layout import SheetLayoutModel
from core.invoice_generator.models.config.styling import SheetStylingModel
from core.invoice_generator.builders.summary import SummaryBuilder
from core.invoice_generator.builders.layout_builder import LayoutBuilder
from core.invoice_generator.builders.image_injector import ImageInjector
from core.invoice_generator.builders.json_template_builder import JsonTemplateStateBuilder
from core.invoice_generator.mappers import resolve_summary_payload
from core.invoice_generator.mappers.models import InvoiceMode
from core.invoice_generator.resolvers.sheet_config_resolver import SheetConfigResolver

logger = logging.getLogger(__name__)


class SheetProcessor(ABC):
    """
    Abstract base class for processing a single worksheet in an invoice workbook.
    Enforces strict typing, single-pass model parsing, and unified sheet finalization.
    """

    def __init__(self, ctx: ProcessorContext):
        # IO Context
        self.output_workbook: Workbook = ctx.io.output_workbook
        self.template_worksheet: Worksheet = ctx.io.template_worksheet
        self.output_worksheet: Worksheet = ctx.io.output_worksheet

        # Sheet & Runtime Config
        self.sheet_name: str = ctx.config.sheet_name
        self.sheet_config: Dict[str, Any] = ctx.config.sheet_config
        self.data_source_indicator: str = ctx.config.data_source_indicator
        self.config_loader = ctx.config.config_loader
        self.invoice_data: InvoiceDocument = ctx.data.invoice_data
        self.args: Any = ctx.data.cli_args
        self.mode: InvoiceMode = ctx.data.mode or InvoiceMode()
        self.processing_successful: bool = True

        # Parse Layout & Styling models once at boundary
        self.sheet_layout: SheetLayoutModel = SheetLayoutModel.model_validate(
            self.sheet_config.get("layout_config", {})
        )
        self.sheet_styling: SheetStylingModel = SheetStylingModel.model_validate(
            self.sheet_config.get("styling_config", {})
        )

        # Header row validation
        self.header_row: int = self.sheet_layout.structure.header_row
        if self.header_row is None:
            raise ConfigurationError(
                f"CRITICAL: No 'header_row' found in configuration for sheet '{self.sheet_name}'."
            )

        # Layout state management
        self.layout_state: SheetLayoutState = SheetLayoutState()
        self.layout_state.ws = self.output_worksheet
        _, column_mapping, _, _ = self.sheet_layout.structure.resolve_mappings(
            DAF_mode=self.mode.DAF_mode,
            custom_mode=self.mode.custom_mode,
        )
        self.layout_state.column_mapping = column_mapping
        self.layout_state.advance_to(self.header_row)

        # Config resolver & template state
        self.resolver: SheetConfigResolver = SheetConfigResolver(
            config_loader=self.config_loader,
            sheet_name=self.sheet_name,
            worksheet=self.output_worksheet,
            invoice_data=self.invoice_data,
            args=self.args,
            mode=self.mode,
        )
        self.template_state_builder: Optional[JsonTemplateStateBuilder] = self._load_template_state()
        self.layout_builder: Optional[LayoutBuilder] = None

    def _load_template_state(self) -> Optional[JsonTemplateStateBuilder]:
        """Loads JsonTemplateStateBuilder from template json config if present."""
        if not self.config_loader:
            return None
        json_config = self.config_loader.get_template_json_config()
        if not json_config or self.sheet_name not in json_config:
            return None
        try:
            return JsonTemplateStateBuilder(sheet_layout_data=json_config[self.sheet_name])
        except Exception as e:
            logger.error(f"Failed to load JsonTemplateStateBuilder for '{self.sheet_name}': {e}")
            return None

    @abstractmethod
    def process(self) -> bool:
        """Main method to orchestrate sheet processing."""
        pass

    def _build_table_layout(
        self,
        table_key: Optional[str] = None,
    ) -> Optional[LayoutBuilder]:
        """Resolves table rows via mapper and executes LayoutBuilder."""
        table_resolver = self.resolver.get_table_data_resolver(table_key=table_key)
        resolved_data = table_resolver.resolve()

        sheet_layout = copy.deepcopy(self.sheet_layout)
        sheet_layout.structure.header_row = self.layout_state.next_free_row

        layout_builder = LayoutBuilder(
            worksheet=self.output_worksheet,
            sheet_styling=self.sheet_styling,
            sheet_layout=sheet_layout,
            resolved_data=resolved_data,
            sheet_name=self.sheet_name,
            args=self.args,
            layout_state=self.layout_state,
        )

        success = layout_builder.build()
        if not success:
            logger.error(f"Failed to build layout for sheet '{self.sheet_name}'")
            return None

        self.layout_builder = layout_builder
        return layout_builder

    def _finalize_sheet(self, last_grid: Any, current_row: int) -> int:
        """Executes page summary, template footer restoration, and image injection."""
        footer_data = self.layout_builder.footer_data if self.layout_builder else None
        sheet_layout = self.layout_builder.sheet_layout if self.layout_builder else self.sheet_layout

        current_row = self._build_page_summary(
            grid=last_grid,
            sheet_layout=sheet_layout,
            footer_data=footer_data,
            current_row=current_row,
        )

        self._restore_template_footer(current_row=current_row, last_grid=last_grid)

        try:
            max_row, col_let = self.layout_state.get_last_cell()
            injector = ImageInjector(worksheet=self.output_worksheet)
            injector.inject_images(anchor_cell=f"{col_let}{max_row}")
        except Exception as e:
            logger.error(f"Failed to inject images on sheet '{self.sheet_name}': {e}", exc_info=True)

        return current_row

    def _build_page_summary(
        self,
        grid: Any,
        sheet_layout: Any,
        footer_data: Optional[Any] = None,
        current_row: Optional[int] = None,
    ) -> int:
        """Builds page-level summary section (e.g. grand total, weight, leather summary)."""
        fallback_row = current_row if current_row is not None else (grid.start_row_index + grid._cursor_row if grid else -1)

        if not sheet_layout or not sheet_layout.summary or not sheet_layout.summary.rows:
            return fallback_row

        logger.info(f"[SheetProcessor] Building page-level summary section for '{self.sheet_name}'")
        try:
            payload = resolve_summary_payload(
                invoice_data=self.invoice_data,
                footer_data_model=footer_data,
            )

            summary_builder = SummaryBuilder(
                grid=grid,
                summary_config=sheet_layout.summary,
                payload=payload,
            )
            next_row = summary_builder.build()

            summary_models = [
                m for m in grid.get_row_models()
                if getattr(m, "row_idx", grid.start_row_index) >= grid.start_row_index
            ]
            self._commit_row_models(summary_models, start_row=grid.start_row_index, next_row=next_row)
            return next_row

        except Exception as e:
            logger.error(f"[SheetProcessor] SummaryBuilder failed: {e}", exc_info=True)
            return fallback_row

    def _commit_row_models(self, row_models: List[Any], start_row: int, next_row: Optional[int] = None) -> None:
        """Commits generated row models through layout_state."""
        if not row_models:
            return
        self.layout_state.write_row_models(row_models, start_row=start_row)
        if next_row is not None:
            self.layout_state.advance_to(next_row)

    def _restore_template_header(self) -> None:
        """Restores template header elements from row 1 to header_row - 1."""
        if not self.template_state_builder:
            return
        _, column_index_mapping, _, _ = self.sheet_layout.structure.resolve_mappings(
            DAF_mode=self.mode.DAF_mode,
            custom_mode=self.mode.custom_mode,
        )
        logger.debug(f"--- RESTORING TEMPLATE HEADER --- sheet: '{self.sheet_name}'")
        self.template_state_builder.restore_header_only(
            target_worksheet=self.output_worksheet,
            mode=self.mode.invoice_format,
            layout_state=self.layout_state,
            column_index_mapping=column_index_mapping,
        )
        logger.debug("Template header restored successfully")

    def _restore_template_footer(self, current_row: int, last_grid: Any) -> None:
        """Restores template footer elements at the specified start row."""
        if not self.template_state_builder:
            logger.debug("Skipping template footer restoration (no template state builder)")
            return

        actual_num_cols = last_grid.num_columns if last_grid else None
        column_index_mapping = getattr(last_grid, "column_index_mapping", None) if last_grid else None

        logger.debug(f"--- RESTORING TEMPLATE FOOTER --- footer_start_row: {current_row}")
        self.template_state_builder.restore_template_footer(
            target_worksheet=self.output_worksheet,
            footer_start_row=current_row,
            actual_num_cols=actual_num_cols,
            mode=self.mode.invoice_format,
            layout_state=self.layout_state,
            column_index_mapping=column_index_mapping,
        )
        logger.debug("Template footer restored successfully")


BaseProcessor = SheetProcessor
