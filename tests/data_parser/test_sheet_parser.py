import json
from decimal import Decimal
from pathlib import Path
import pytest
from openpyxl import Workbook

from core.data_parser import sheet_parser
from core.data_parser.data_processor.aggregations.schema import (
    DAF_SUM_COLUMNS,
    INVOICE_FOOTER_COLUMNS,
)
from core.data_parser.pipeline import run_data_parser
from core.data_parser.validation import DataValidationError
from core.models import InvoiceDocument


def test_sheet_parser_detects_duplicate_col_amount():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=1, column=1, value="P.O. No.")
    ws.cell(row=1, column=2, value="Quantity")
    ws.cell(row=1, column=3, value="Amount")
    ws.cell(row=1, column=4, value="Total value(USD)")

    ws.cell(row=2, column=1, value="PO-100")
    ws.cell(row=2, column=2, value=10)
    ws.cell(row=2, column=3, value=100.0)
    ws.cell(row=2, column=4, value=100.0)

    with pytest.raises(DataValidationError) as exc_info:
        sheet_parser.find_and_map_smart_headers(ws)

    err_msg = str(exc_info.value)
    assert (
        "Duplicate 'col_amount' columns detected" in err_msg
        or "Duplicate mapping detected" in err_msg
    )


def test_greedy_selection_mapping_precedence():
    wb = Workbook()
    ws = wb.active

    ws.cell(row=1, column=1, value="P.O. No.")
    ws.cell(row=2, column=1, value="PO-100")

    ws.cell(row=1, column=2, value="Net Weight")
    ws.cell(row=2, column=2, value="ABC")

    ws.cell(row=1, column=3, value="Net Weight")
    ws.cell(row=2, column=3, value=10.5)

    mapping, _score, _header_text_matches = sheet_parser._process_row(ws, 1)

    assert mapping.get("col_net") == "C"


def test_extract_multiple_tables_raises_on_scan_limit_truncation(monkeypatch):
    monkeypatch.setattr(sheet_parser, "MAX_DATA_ROWS_TO_SCAN", 2)

    # 3 data rows under limit=2 -> must raise DataValidationError instead of silently truncating
    wb = Workbook()
    ws = wb.active
    ws.append(["P.O. No.", "Item", "Qty"])
    ws.append(["PO-1", "ITEM-1", 10])
    ws.append(["PO-1", "ITEM-2", 20])
    ws.append(["PO-1", "ITEM-3", 30])

    col_map = {"col_po": "A", "col_item": "B", "col_qty_pcs": "C"}
    with pytest.raises(DataValidationError, match="maximum scan limit"):
        sheet_parser.extract_multiple_tables(ws, [1], col_map, parser_mode="summary")

    # 2 data rows followed by TOTAL row at row 4 -> must NOT raise
    wb_ok = Workbook()
    ws_ok = wb_ok.active
    ws_ok.append(["P.O. No.", "Item", "Qty"])
    ws_ok.append(["PO-1", "ITEM-1", 10])
    ws_ok.append(["PO-1", "ITEM-2", 20])
    ws_ok.append(["TOTAL", "", 30])

    tables = sheet_parser.extract_multiple_tables(ws_ok, [1], col_map, parser_mode="summary")
    assert len(tables) == 1
    assert len(tables[0]) == 2


def test_end_to_end_jf25057_totals_and_json_roundtrip(tmp_path: Path):
    fixture_xlsx = Path("tests/fixtures/shipping_lists/JF25057.xlsx")
    res = run_data_parser(
        input_excel_override=str(fixture_xlsx),
        output_dir_override=str(tmp_path),
        ignore_tare_warning=True,
        ignore_cbm_warning=True,
    )
    doc = res.document
    assert doc is not None
    assert len(doc.detail_tables) == 1
    assert len(doc.detail_tables[0]) == 43

    gt = doc.footer_data.grand_total
    assert gt.col_qty_pcs == 3586
    assert gt.col_pallet_count == 25
    assert gt.col_qty_sf == Decimal("177113.60")
    assert gt.col_net == Decimal("15128.50")
    assert gt.col_gross == Decimal("16233.50")
    assert gt.col_cbm == Decimal("55.57")
    assert gt.col_amount == Decimal("227272.75")

    for view in ("standard", "custom", "manifest_by_pallet_per_po", "item_merged"):
        rows = getattr(doc.aggregations, view)
        for col in INVOICE_FOOTER_COLUMNS:
            assert sum(getattr(r, col) for r in rows) == getattr(gt, col), f"{view}.{col}"
    for col in DAF_SUM_COLUMNS:
        assert sum(getattr(r, col) for r in doc.aggregations.daf) == getattr(gt, col), f"daf.{col}"

    reloaded = InvoiceDocument.model_validate(
        json.loads(Path(res.output_json_path).read_text(encoding="utf-8"))
    )
    assert reloaded.footer_data.grand_total == gt
    assert reloaded.footer_data.table_totals == doc.footer_data.table_totals
    for view in ("standard", "custom", "manifest_by_pallet_per_po", "item_merged", "daf"):
        assert getattr(reloaded.aggregations, view) == getattr(doc.aggregations, view)


def test_load_and_extract_tables_scans_other_sheet_when_active_has_no_headers(tmp_path: Path):
    import openpyxl
    from core.data_parser.pipeline import _load_and_extract_tables
    from core.utils.pipeline_monitor import PipelineMonitor

    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "Sheet1"
    ws_data.append(["PO", "ITEM", "PCS", "SQFT", "PALLET", "UNIT PRICE", "AMOUNT"])
    ws_data.append(["PO-101", "ITEM-1", 10, 50.0, 1, 2.0, 100.0])

    ws_notes = wb.create_sheet("NotesTab")
    ws_notes.append(["Summary report only, no shipping headers"])
    wb.active = wb.sheetnames.index("NotesTab")

    xlsx_path = tmp_path / "multi_tab.xlsx"
    wb.save(xlsx_path)

    monitor = PipelineMonitor(xlsx_path, "Data Parser")
    sheet_name, col_map, tables = _load_and_extract_tables(str(xlsx_path), "default", monitor)
    assert sheet_name == "Sheet1"
    assert "col_po" in col_map
    assert len(tables) == 1
    assert len(tables[0]) == 1
