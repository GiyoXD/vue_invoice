import logging
from typing import List

from core.invoice_generator.models.config.sheet_layout import ColumnDef

from .table_grid import TableGrid
from .base import TableSectionBuilder

logger = logging.getLogger(__name__)


class TableHeaderBuilder(TableSectionBuilder):
    def __init__(self, grid: TableGrid, columns: List[ColumnDef]):
        """
        Initialize TableHeaderBuilder with typed column definitions and a grid.

        Args:
            grid: The Grid instance to draw the header on.
            columns: Non-empty list of ColumnDef objects.
        """
        if not columns:
            logger.error("TableHeaderBuilder: No columns provided!")
            raise ValueError("No columns provided")

        super().__init__(grid)
        self.columns = columns

    def build(self) -> None:
        self.grid.mark_section_start("header")

        header_row_count = 1
        for column in self.columns:
            has_sub_headers = bool(column.children and column.show_child_headers)
            col_span = len(column.children) if column.children else column.colspan
            row_span = 1 if has_sub_headers else column.rowspan

            if column.id:
                self.grid.write(0, column.id, column.header, context="header")
                self.grid.merge(0, column.id, rowspan=row_span, colspan=col_span)

            if has_sub_headers:
                header_row_count = max(header_row_count, 2)
                for sub_column in column.children:
                    if sub_column.id:
                        self.grid.write(1, sub_column.id, sub_column.header, context="header")
            else:
                header_row_count = max(header_row_count, row_span)

        self.grid.advance_row(header_row_count)
        self.grid.mark_section_end("header")
