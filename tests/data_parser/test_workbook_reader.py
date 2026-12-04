import datetime
import io
import math

import openpyxl
import pytest
import xlrd

from core.data_parser.workbook_reader import ExcelWorkbookReader, _convert_xls_cell, _is_ole2_xls


def test_convert_xls_cell_types():
    datemode = 0  # 1900 date system

    assert _convert_xls_cell(xlrd.XL_CELL_EMPTY, "", datemode) is None
    assert _convert_xls_cell(xlrd.XL_CELL_BLANK, "", datemode) is None
    assert _convert_xls_cell(xlrd.XL_CELL_TEXT, "PO-123", datemode) == "PO-123"

    int_val = _convert_xls_cell(xlrd.XL_CELL_NUMBER, 179.0, datemode)
    assert int_val == 179
    assert type(int_val) is int

    float_val = _convert_xls_cell(xlrd.XL_CELL_NUMBER, 12.5, datemode)
    assert float_val == pytest.approx(12.5)
    assert isinstance(float_val, float)

    assert math.isnan(_convert_xls_cell(xlrd.XL_CELL_NUMBER, float("nan"), datemode))
    assert _convert_xls_cell(xlrd.XL_CELL_NUMBER, float("inf"), datemode) == float("inf")

    dt = _convert_xls_cell(xlrd.XL_CELL_DATE, 46202.0, datemode)
    assert isinstance(dt, datetime.datetime)
    assert dt == datetime.datetime(2026, 6, 29, 0, 0)

    assert _convert_xls_cell(xlrd.XL_CELL_BOOLEAN, 1, datemode) is True
    assert _convert_xls_cell(xlrd.XL_CELL_BOOLEAN, 0, datemode) is False
    assert _convert_xls_cell(xlrd.XL_CELL_ERROR, 42, datemode) == "#N/A"


def _build_sample_xls_bytes() -> bytes:
    xlwt = pytest.importorskip("xlwt")
    wb = xlwt.Workbook()

    ws1 = wb.add_sheet("Summary")
    ws1.write(0, 0, "Title")

    ws2 = wb.add_sheet("Data")
    ws2.write(0, 0, "Header")
    ws2.write(1, 0, "TTX26003")
    ws2.write(1, 1, 179)
    ws2.write(1, 2, 12672.9)

    date_style = xlwt.XFStyle()
    date_style.num_format_str = "YYYY-MM-DD"
    ws2.write(1, 3, datetime.datetime(2026, 6, 29), date_style)
    ws2.write(1, 4, True)

    ws1.sheet_selected = False
    ws2.sheet_selected = True
    wb.active_sheet = 1

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_reader_loads_xlsx_from_path_and_buffer(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "PO"
    ws["B1"] = 42

    xlsx_path = tmp_path / "sample.xlsx"
    wb.save(xlsx_path)

    assert not _is_ole2_xls(xlsx_path, is_buffer=False)
    with ExcelWorkbookReader(xlsx_path) as reader:
        loaded = reader.load_sheet()
        assert loaded.title == "Sheet1"
        assert loaded["A1"].value == "PO"
        assert loaded["B1"].value == 42

    buf = io.BytesIO(xlsx_path.read_bytes())
    assert not _is_ole2_xls(buf, is_buffer=True)
    assert buf.tell() == 0
    with ExcelWorkbookReader(buf) as reader:
        loaded = reader.load_sheet()
        assert loaded["A1"].value == "PO"
        assert loaded["B1"].value == 42


def test_reader_loads_xls_from_path_and_buffer(tmp_path):
    xls_bytes = _build_sample_xls_bytes()
    xls_path = tmp_path / "sample.xls"
    xls_path.write_bytes(xls_bytes)

    assert _is_ole2_xls(xls_path, is_buffer=False)
    with ExcelWorkbookReader(xls_path) as reader:
        active = reader.load_sheet()
        assert active.title == "Data"
        assert active["A2"].value == "TTX26003"
        assert active["B2"].value == 179
        assert type(active["B2"].value) is int
        assert active["C2"].value == pytest.approx(12672.9)
        assert active["D2"].value == datetime.datetime(2026, 6, 29, 0, 0)
        assert active["E2"].value is True

        explicit = reader.load_sheet(sheet_name="Summary")
        assert explicit["A1"].value == "Title"

    buf = io.BytesIO(xls_bytes)
    assert _is_ole2_xls(buf, is_buffer=True)
    assert buf.tell() == 0
    with ExcelWorkbookReader(buf) as reader:
        active = reader.load_sheet()
        assert buf.tell() == 0
        assert active.title == "Data"
        assert active["A2"].value == "TTX26003"
        assert active["B2"].value == 179
