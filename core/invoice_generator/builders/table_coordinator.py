import logging
from typing import Any, Dict, Optional

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .table import TableBuilder
from .table.builder import TableBuilderConfig
from ..mappers.models import InvoiceMode, MappedTableData
from ..models.config.sheet_layout import SheetLayoutModel
from ..models.config.styling import SheetStylingModel
from ..models.footer import FooterData
from ..models.sheet_state import SheetLayoutState
from ..utils.row_merges import apply_vertical_merges

logger = logging.getLogger(__name__)


class TableCoordinator:
    """
    Coordinates table resolution, TableBuilder execution, template header restoration,
    and column sizing for a worksheet layout.
    """

    def __init__(
        self,
        worksheet: Worksheet,
        sheet_styling: SheetStylingModel,
        sheet_layout: SheetLayoutModel,
        resolved_data: MappedTableData,
        sheet_name: str,
        mode: Optional[InvoiceMode] = None,
        layout_state: Optional[SheetLayoutState] = None,
    ):
        self.worksheet = worksheet
        self.sheet_styling = sheet_styling
        self.sheet_layout = sheet_layout
        self.resolved_data = resolved_data
        self.sheet_name = sheet_name
        self.mode = mode or InvoiceMode()
        self.layout_state = layout_state or SheetLayoutState()

        # Output states
        self.next_row_after_footer: int = -1
        self.data_start_row: int = -1
        self.data_end_row: int = -1
        self.footer_data: Optional[FooterData] = None
        self.grid: Any = None
        self.column_index_mapping: Dict[int, Optional[int]] = {}

        logger.debug(f"TableCoordinator initialized for '{self.sheet_name}'")

    def build(self) -> bool:
        """Executes table rendering, header restoration, and column sizing."""
        header_row = self.sheet_layout.structure.header_row
        table_header_row = self.layout_state.next_free_row if self.layout_state else header_row

        daf_mode = self.mode.DAF_mode
        custom_mode = self.mode.custom_mode

        if self.sheet_layout.active_columns and self.sheet_layout.column_mapping:
            sheet_layout = self.sheet_layout
        else:
            sheet_layout = self.sheet_layout.model_copy(deep=True)
            sheet_layout.apply_column_layout(DAF_mode=daf_mode, custom_mode=custom_mode)

        # Prepare table rows and footer
        resolved_data = self.resolved_data
        resolved_data.data_rows = apply_vertical_merges(resolved_data.data_rows)

        # DAF Unit Price formatting
        sheet_styling = self.sheet_styling
        if daf_mode and sheet_styling and "col_unit_price" in sheet_styling.columns:
            sheet_styling = sheet_styling.model_copy(deep=True)
            sheet_styling.columns["col_unit_price"].format = "#,##0.0000000"

        # Delegate table rendering to TableBuilder
        config = TableBuilderConfig(
            worksheet=self.worksheet,
            sheet_styling=sheet_styling,
            sheet_layout=sheet_layout,
            resolved_data=resolved_data,
        )
        table_builder = TableBuilder(config=config)
        if not table_builder.build(start_row=table_header_row, layout_state=self.layout_state):
            logger.error(f"Table building failed on sheet '{self.sheet_name}'")
            return False

        self.grid = table_builder.grid
        self.footer_data = table_builder.footer_data
        self.data_start_row = table_builder.data_start_row
        self.data_end_row = table_builder.data_end_row
        self.next_row_after_footer = table_builder.next_row_after_footer
        self.column_index_mapping = getattr(table_builder, "column_index_mapping", {})

        self._apply_column_widths()
        logger.debug(f"Layout built successfully for sheet '{self.sheet_name}'")
        return True

    def _apply_column_widths(self) -> None:
        """Applies configured column widths to output worksheet."""
        col_id_to_idx = self.grid.column_mapping if self.grid else {}
        widths: Dict[str, float] = {}

        def extract(cols):
            for col in cols:
                if col.id and col.width is not None:
                    widths[col.id] = col.width
                if col.children:
                    extract(col.children)

        extract(self.sheet_layout.structure.columns)
        for col_id, col_idx in col_id_to_idx.items():
            width = widths.get(col_id)
            if width:
                col_letter = get_column_letter(col_idx)
                self.worksheet.column_dimensions[col_letter].width = float(width)

