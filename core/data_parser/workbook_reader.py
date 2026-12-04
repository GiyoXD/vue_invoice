import logging
import math
import os
from typing import Any, BinaryIO, Optional, Union

import openpyxl
import xlrd
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

logger = logging.getLogger(__name__)

_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _is_ole2_xls(source: Union[str, os.PathLike[str], BinaryIO], is_buffer: bool) -> bool:
    """Return True if the source begins with the OLE2 compound-file header used by .xls files."""
    if is_buffer:
        pos = source.tell()
        try:
            header = source.read(len(_OLE2_MAGIC))
        finally:
            source.seek(pos)
        return header == _OLE2_MAGIC

    with open(source, "rb") as f:
        return f.read(len(_OLE2_MAGIC)) == _OLE2_MAGIC


def _convert_xls_cell(cell_type: int, value: Any, datemode: int) -> Any:
    """Convert an xlrd cell value into the corresponding openpyxl Python value."""
    if cell_type in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if cell_type == xlrd.XL_CELL_TEXT:
        return value
    if cell_type == xlrd.XL_CELL_NUMBER:
        if isinstance(value, float) and math.isfinite(value) and value.is_integer():
            return int(value)
        return value
    if cell_type == xlrd.XL_CELL_DATE:
        return xlrd.xldate.xldate_as_datetime(value, datemode)
    if cell_type == xlrd.XL_CELL_BOOLEAN:
        return bool(value)
    if cell_type == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(value)
    return value


def _load_xls_workbook(source: Union[str, os.PathLike[str], BinaryIO], is_buffer: bool) -> Workbook:
    """Load a legacy .xls workbook with xlrd and populate an in-memory openpyxl Workbook."""
    if is_buffer:
        pos = source.tell()
        try:
            raw_bytes = source.read()
        finally:
            source.seek(pos)
        xls_book = xlrd.open_workbook(file_contents=raw_bytes)
    else:
        xls_book = xlrd.open_workbook(filename=os.fspath(source))

    wb = Workbook()
    default_ws = wb.active
    if default_ws is not None:
        wb.remove(default_ws)

    active_index = 0
    for idx, xls_sheet in enumerate(xls_book.sheets()):
        ws = wb.create_sheet(title=xls_sheet.name)
        if getattr(xls_sheet, "sheet_selected", 0):
            active_index = idx
        for r in range(xls_sheet.nrows):
            for c in range(xls_sheet.ncols):
                converted = _convert_xls_cell(
                    xls_sheet.cell_type(r, c),
                    xls_sheet.cell_value(r, c),
                    xls_book.datemode,
                )
                if converted is not None:
                    ws.cell(row=r + 1, column=c + 1, value=converted)

    if wb.worksheets:
        wb.active = active_index
    return wb


class ExcelWorkbookReader:
    """Handles loading and accessing data from Excel files using openpyxl."""

    def __init__(self, file_path_or_buffer: Union[str, os.PathLike[str], BinaryIO]) -> None:
        self.is_buffer: bool = hasattr(file_path_or_buffer, "read")

        if not self.is_buffer:
            if not os.path.exists(file_path_or_buffer):
                logger.error(f"File not found: {file_path_or_buffer}")
                raise FileNotFoundError(f"The file '{file_path_or_buffer}' was not found.")

        self.file_path: Union[str, os.PathLike[str], BinaryIO] = file_path_or_buffer
        self.workbook: Optional[Workbook] = None
        self.sheet: Optional[Worksheet] = None

    def __enter__(self) -> "ExcelWorkbookReader":
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()

    def load_sheet(
        self,
        sheet_name: Optional[str] = None,
        data_only: bool = True,
        fallback_to_active: bool = True,
    ) -> Worksheet:
        """
        Loads the workbook and a specific sheet.

        Args:
            sheet_name (str, optional): Name of the sheet. Defaults to None (active sheet).
            data_only (bool, optional): Get cell values (True) or formulas (False). Defaults to True.
            fallback_to_active (bool, optional): If sheet_name not found, fallback to active sheet. Defaults to True.

        Returns:
            openpyxl.worksheet.worksheet.Worksheet: The loaded sheet object.
        """
        try:
            if _is_ole2_xls(self.file_path, self.is_buffer):
                self.workbook = _load_xls_workbook(self.file_path, self.is_buffer)
            else:
                self.workbook = openpyxl.load_workbook(self.file_path, data_only=data_only)

            if sheet_name:
                if sheet_name in self.workbook.sheetnames:
                    self.sheet = self.workbook[sheet_name]
                else:
                    normalized_target = sheet_name.strip().lower()
                    sheet_map = {name.strip().lower(): name for name in self.workbook.sheetnames}
                    if normalized_target in sheet_map:
                        self.sheet = self.workbook[sheet_map[normalized_target]]
                    elif fallback_to_active:
                        logger.warning(
                            f"Sheet '{sheet_name}' not found in workbook. "
                            f"Falling back to active sheet '{self.workbook.active.title}'."
                        )
                        self.sheet = self.workbook.active
                    else:
                        raise KeyError(f"Sheet '{sheet_name}' not found. Available sheets: {self.workbook.sheetnames}")
            else:
                self.sheet = self.workbook.active

            logger.debug(f"Loaded sheet '{self.sheet.title}' ({self.sheet.max_row} rows, {self.sheet.max_column} cols)")
            return self.sheet
        except Exception as e:
            target_name = getattr(self.file_path, 'name', 'in-memory buffer') if self.is_buffer else str(self.file_path)
            logger.error(f"Failed to load workbook/sheet from '{target_name}': {e}", exc_info=True)
            self.close()
            raise

    def get_sheet(self) -> Optional[Worksheet]:
        """Returns the currently loaded sheet object."""
        if not self.sheet:
            logger.warning("Sheet not loaded. Call load_sheet() first.")
        return self.sheet

    def close(self) -> None:
        """Closes the workbook if it's open."""
        if self.workbook:
            try:
                self.workbook.close()
                logger.info(f"Closed workbook object reference for: {self.file_path}")
            except Exception as e:
                logger.warning(f"Exception while closing workbook reference (this is usually okay): {e}")
            finally:
                self.workbook = None
                self.sheet = None