# invoice_generator/processors/single_table_processor.py
import logging
from .base_processor import SheetProcessor

logger = logging.getLogger(__name__)


class SingleTableProcessor(SheetProcessor):
    """
    Processes a worksheet configured to have a single main data table.
    Delegates table layout execution and sheet finalization to SheetProcessor.
    """

    def process(self) -> bool:
        """Executes processing for a single-table sheet."""
        if not self.template_state_builder:
            logger.error(f"No template state found for sheet '{self.sheet_name}'")
            return False

        self._restore_template_header()

        builder = self._build_table_layout(table_key=None)
        if not builder or not builder.grid:
            logger.error(f"Failed to build layout for sheet '{self.sheet_name}'")
            return False

        self._finalize_sheet(
            last_grid=builder.grid,
            current_row=builder.next_row_after_footer,
        )

        logger.debug(f"Successfully processed single table sheet '{self.sheet_name}'")
        return True
