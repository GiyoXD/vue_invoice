from openpyxl import Workbook
from openpyxl.utils import column_index_from_string, coordinate_to_tuple
from openpyxl.utils.units import pixels_to_EMU

from core.invoice_generator.builders.image_injector import (
    STAMP_ANCHOR_PATTERN,
    ImageInjector,
    StampAnchor,
    find_stamp_anchor,
)
from core.invoice_generator.builders.table.table_grid import TableGrid
from core.invoice_generator.models.sheet_state import SheetLayoutState
from core.invoice_generator.processors.sheet_processor import SheetProcessor


def test_find_stamp_anchor_vertical_walk_default_and_custom_row_heights():
    wb = Workbook()
    ws = wb.active
    ws["G10"] = "ZENG XUELI"
    # Default row height is 15 pt = 20 px.
    # For stamp_height=50 px: row 9 (20px) + row 8 (20px) + 10px of row 7 -> row 7 with offset 10px.
    # Make column G wide enough (15 chars = 110px) for stamp_width=50px -> col_offset = (110-50)/2 = 30px.
    ws.column_dimensions["G"].width = 15

    anchor = find_stamp_anchor(ws, stamp_width=50, stamp_height=50)
    assert anchor == StampAnchor(cell="G7", col_offset_px=30, row_offset_px=10)

    # Custom row heights above G10: row 9 = 30pt (40px), row 8 = 15pt (20px) -> 50px fits with 10px into row 8
    ws.row_dimensions[9].height = 30
    anchor_custom = find_stamp_anchor(ws, stamp_width=50, stamp_height=50)
    assert anchor_custom == StampAnchor(cell="G8", col_offset_px=30, row_offset_px=10)


def test_find_stamp_anchor_horizontal_centering_single_and_merged():
    wb = Workbook()
    ws = wb.active
    ws.column_dimensions["F"].width = 15  # 110 px
    ws.column_dimensions["G"].width = 15  # 110 px
    ws["G10"] = "ZENG XUELI"

    # Stamp wider than col G (110px): stamp_width=210px -> overflows 50px to the left into col F (offset 110-50=60)
    anchor_single = find_stamp_anchor(ws, stamp_width=210, stamp_height=40)
    assert anchor_single == StampAnchor(cell="F8", col_offset_px=60, row_offset_px=0)

    # Merged span F12:H12 (3 cols * 110px = 330px); stamp_width=210px -> dx = (330-210)/2 = 60px inside col F
    ws2 = wb.create_sheet("Merged")
    for col in ("F", "G", "H"):
        ws2.column_dimensions[col].width = 15
    ws2.merge_cells("F12:H12")
    ws2["F12"] = "ZENG XUELI"

    anchor_merged = find_stamp_anchor(ws2, stamp_width=210, stamp_height=40)
    assert anchor_merged == StampAnchor(cell="F10", col_offset_px=60, row_offset_px=0)

    # Very narrow stamp centered in wide merged span that shifts right past first column (F=50px, G=110px, H=110px -> 270px; stamp=30 -> dx=120 -> col G + 70px)
    ws3 = wb.create_sheet("MergedRightShift")
    ws3.column_dimensions["F"].width = (50 - 5) / 7
    ws3.column_dimensions["G"].width = 15
    ws3.column_dimensions["H"].width = 15
    ws3.merge_cells("F12:H12")
    ws3["F12"] = "ZENG XUELI"

    anchor_shifted = find_stamp_anchor(ws3, stamp_width=30, stamp_height=40)
    assert anchor_shifted == StampAnchor(cell="G10", col_offset_px=70, row_offset_px=0)


def test_find_stamp_anchor_regex_flexibility():
    wb = Workbook()
    ws = wb.active
    ws["I10"] = "  zeng   xueli  "
    ws.column_dimensions["I"].width = 15
    assert find_stamp_anchor(ws, stamp_width=50, stamp_height=40) == StampAnchor(
        cell="I8", col_offset_px=30, row_offset_px=0
    )

    ws2 = wb.create_sheet("Newline")
    ws2["D10"] = "ZENG\nXUELI"
    ws2.column_dimensions["D"].width = 15
    assert find_stamp_anchor(ws2, stamp_width=50, stamp_height=40) == StampAnchor(
        cell="D8", col_offset_px=30, row_offset_px=0
    )


def test_find_stamp_anchor_clamps_at_row_1_and_col_a():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "ZENG XUELI"

    anchor = find_stamp_anchor(ws, stamp_width=249, stamp_height=163)
    assert anchor == StampAnchor(cell="A1", col_offset_px=0, row_offset_px=0)


def test_find_stamp_anchor_no_match():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = 12345
    ws["B2"] = None
    ws["C3"] = "ZENG"
    ws["D4"] = "AUTHORIZED SIGNATURE"

    assert find_stamp_anchor(ws, stamp_width=249, stamp_height=163) is None


def test_find_stamp_anchor_multiple_matches_returns_first():
    wb = Workbook()
    ws = wb.active
    ws.column_dimensions["F"].width = 15
    ws["F10"] = "ZENG XUELI"
    ws["F11"] = "ZENG XUELI"

    assert find_stamp_anchor(ws, stamp_width=50, stamp_height=40) == StampAnchor(
        cell="F8", col_offset_px=30, row_offset_px=0
    )


def test_inject_images_with_pattern_offsets_both_stamp_and_signature():
    wb = Workbook()
    ws = wb.active
    ws["G35"] = "ZENG XUELI"
    for col in ("F", "G", "H"):
        ws.column_dimensions[col].width = 16
    for r in range(25, 36):
        ws.row_dimensions[r].height = 30  # 40px per row

    ImageInjector(worksheet=ws).inject_images(
        anchor_cell="H40",
        anchor_pattern=STAMP_ANCHOR_PATTERN,
    )

    assert len(ws._images) == 2
    stamp_img, sig_img = ws._images[0], ws._images[1]

    resolved = find_stamp_anchor(ws, stamp_width=stamp_img.width, stamp_height=stamp_img.height)
    assert resolved is not None
    expected_row, expected_col = coordinate_to_tuple(resolved.cell)

    assert stamp_img.anchor._from.col == expected_col - 1
    assert stamp_img.anchor._from.row == expected_row - 1
    assert stamp_img.anchor._from.colOff == pixels_to_EMU(resolved.col_offset_px)
    assert stamp_img.anchor._from.rowOff == pixels_to_EMU(resolved.row_offset_px)
    assert resolved.row_offset_px >= 0
    assert resolved.col_offset_px >= 0

    assert sig_img.anchor._from.col == expected_col - 1
    assert sig_img.anchor._from.row == expected_row - 1
    assert sig_img.anchor._from.colOff == pixels_to_EMU(resolved.col_offset_px + int(stamp_img.width * 0.35))
    assert sig_img.anchor._from.rowOff == pixels_to_EMU(resolved.row_offset_px + int(stamp_img.height * 0.25))

    # Fallback when pattern does not match
    ws_fallback = wb.create_sheet("NoMatch")
    ImageInjector(worksheet=ws_fallback).inject_images(
        anchor_cell="E14",
        anchor_pattern=STAMP_ANCHOR_PATTERN,
    )
    assert len(ws_fallback._images) == 2
    assert ws_fallback._images[0].anchor == "E14"


def _make_minimal_processor(ws) -> SheetProcessor:
    proc = SheetProcessor.__new__(SheetProcessor)
    proc.output_worksheet = ws
    proc.sheet_name = ws.title
    proc.template_restorer = None
    proc.layout_state = SheetLayoutState()
    proc.layout_state.bind(ws, {"col_a": 1, "col_e": 5}, style_registry=None)
    proc.layout_state.advance_to(15)
    proc._apply_column_widths = lambda: None
    proc._build_page_summary = lambda grid, footer_data, current_row: current_row
    proc._restore_template_footer = lambda current_row: None
    return proc


def test_finalize_sheet_anchors_above_zeng_xueli_or_falls_back_to_last_cell():
    wb = Workbook()
    ws_match = wb.active
    ws_match["G35"] = "ZENG XUELI"
    for col in ("F", "G"):
        ws_match.column_dimensions[col].width = 16
    for r in range(25, 36):
        ws_match.row_dimensions[r].height = 30
    proc_match = _make_minimal_processor(ws_match)
    grid_match = TableGrid(column_mapping={"col_a": 1}, style_registry=None)

    proc_match._finalize_sheet(last_grid=grid_match, footer_data=None, current_row=15)
    assert len(ws_match._images) == 2
    stamp_anchor = ws_match._images[0].anchor._from
    # Centered left of G into F (col index 5 0-based), well above row 35 (row index 34 0-based)
    assert stamp_anchor.col == column_index_from_string("F") - 1
    assert stamp_anchor.row < 34

    ws_fallback = wb.create_sheet("NoMatch")
    proc_fallback = _make_minimal_processor(ws_fallback)
    grid_fallback = TableGrid(column_mapping={"col_a": 1}, style_registry=None)

    proc_fallback._finalize_sheet(last_grid=grid_fallback, footer_data=None, current_row=15)
    assert len(ws_fallback._images) == 2
    assert ws_fallback._images[0].anchor == "E14"
