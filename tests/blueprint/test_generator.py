import json
import pytest
import openpyxl
from pathlib import Path
from unittest.mock import MagicMock
from core.blueprint_generator.generator import BlueprintGenerator, BlueprintGenerationOptions
from core.blueprint_generator.internal.scanner import TemplateAnalysisResult, SheetAnalysis
from core.database.db_manager import Blueprint, BlueprintTemplate

def create_valid_test_xlsx(path: Path):
    """Creates a minimal valid Excel template on disk for generator tests."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Invoice"
    
    # Headers at Row 3
    ws.cell(row=3, column=1, value="Mark & No")
    ws.cell(row=3, column=2, value="P.O. No.")
    ws.cell(row=3, column=3, value="Quantity")
    ws.cell(row=3, column=4, value="Unit Price")
    ws.cell(row=3, column=5, value="Amount")
    
    # Static column value (Description Fallback) in Column 1, Row 4
    ws.cell(row=4, column=1, value="DES: MOCK LEATHER PRODUCT")
    ws.cell(row=4, column=2, value="PO-12345")
    ws.cell(row=4, column=3, value=10)
    ws.cell(row=4, column=4, value=15.0)
    ws.cell(row=4, column=5, value=150.0)
    
    # HS Code in Row 8
    ws.cell(row=8, column=4, value="HS CODE: 4107.12.00")
    
    # Footer Row at Row 10
    ws.cell(row=10, column=2, value="TOTAL:")
    ws.cell(row=10, column=5, value=150.0)
    
    wb.save(path)


def test_generator_load_mapping_config():
    generator = BlueprintGenerator()
    config = generator._load_mapping_config()
    assert isinstance(config, dict)
    assert "footer_label_mappings" in config
    assert "header_text_mappings" in config


def test_generator_build_table_info():
    generator = BlueprintGenerator()
    
    # Mock template analysis result with 2 sheets
    # Sourcing algorithm should prefer "Packing list" sheet hs_code
    # and NOT duplicate fallback_description in table_info
    sheet_pl = MagicMock(spec=SheetAnalysis)
    sheet_pl.name = "Packing list"
    sheet_pl.static_content_hints = {"description_fallback": "MOCK DESC"}
    sheet_pl.footer_info = MagicMock()
    sheet_pl.footer_info.hs_code_text = "HS 4107"
    
    sheet_inv = MagicMock(spec=SheetAnalysis)
    sheet_inv.name = "Invoice"
    sheet_inv.static_content_hints = {"description_fallback": "INV DESC"}
    sheet_inv.footer_info = MagicMock()
    sheet_inv.footer_info.hs_code_text = "HS 9999"
    
    analysis = MagicMock(spec=TemplateAnalysisResult)
    analysis.sheets = [sheet_inv, sheet_pl]
    
    table_info = generator._build_table_info(analysis)
    assert "fallback_description" not in table_info
    assert table_info["hs_code"] == "HS 4107"


def test_generator_preserve_user_overrides():
    from core.models import TemplateLayout

    generator = BlueprintGenerator()
    
    # Mock newly generated typed TemplateLayout map
    layouts = {
        "Invoice": TemplateLayout.model_validate({
            "header_rows": [
                {
                    "relative_index": 0,
                    "cells": [
                        {"col_index": 1, "value": "New Value A1"},
                        {"col_index": 2, "value": "New Value B2"}
                    ]
                }
            ],
            "footer_rows": [
                {
                    "relative_index": 0,
                    "cells": [
                        {"col_index": 1, "value": "New Footer 1"}
                    ]
                }
            ],
            "col_widths": {}
        })
    }
    
    # Mock old template config data
    old_data = {
        "notes": "User saved notes",
        "template_layout": {
            "Invoice": {
                "header_rows": [
                    {
                        "relative_index": 0,
                        "cells": [
                            {
                                "col_index": 1,
                                "value": {"default": "Old Plain", "standard": "Override Standard", "daf": "Override Daf"}
                            }
                        ]
                    }
                ],
                "footer_rows": [
                    {
                        "relative_index": 0,
                        "cells": [
                            {
                                "col_index": 1,
                                "value": {"default": "Old Footer", "standard": "Override Footer Standard"}
                            }
                        ]
                    }
                ],
                "col_widths": {}
            }
        }
    }
    
    preserved_notes = generator._merge_existing_overrides(layouts, old_data)
    
    assert preserved_notes == "User saved notes"
    sheet = layouts["Invoice"]
    
    # A1 override should merge the NEW default value with the OLD standard/daf overrides
    row0 = next(r for r in sheet.header_rows if r.relative_index == 0)
    cell_a1 = next(c for c in row0.cells if c.col_index == 1)
    assert isinstance(cell_a1.value, dict)
    assert cell_a1.value["default"] == "New Value A1"
    assert cell_a1.value["standard"] == "Override Standard"
    assert cell_a1.value["daf"] == "Override Daf"
    
    # B2 was not overridden in old, so it remains a plain string
    cell_b2 = next(c for c in row0.cells if c.col_index == 2)
    assert cell_b2.value == "New Value B2"
    
    # Footer row relative_index=0 col_index=1 should merge the NEW default with the OLD overrides
    frow0 = next(r for r in sheet.footer_rows if r.relative_index == 0)
    fcell1 = next(c for c in frow0.cells if c.col_index == 1)
    assert isinstance(fcell1.value, dict)
    assert fcell1.value["default"] == "New Footer 1"
    assert fcell1.value["standard"] == "Override Footer Standard"


def test_generator_merge_existing_overrides_preserves_default_on_dict_cells():
    from core.models import TemplateLayout

    generator = BlueprintGenerator()
    layouts = {
        "Invoice": TemplateLayout.model_validate({
            "header_rows": [
                {
                    "relative_index": 0,
                    "cells": [{"col_index": 1, "value": "New Value A1"}],
                }
            ],
            "footer_rows": [
                {
                    "relative_index": 0,
                    "cells": [{"col_index": 1, "value": "New Footer 1"}],
                }
            ],
            "col_widths": {},
        })
    }
    old_data = {
        "notes": "User saved notes",
        "template_layout": {
            "Invoice": {
                "header_rows": [
                    {
                        "relative_index": 0,
                        "cells": [
                            {
                                "col_index": 1,
                                "value": {
                                    "default": "Old Plain",
                                    "standard": "Override Standard",
                                    "daf": "Override Daf",
                                },
                            }
                        ],
                    }
                ],
                "footer_rows": [
                    {
                        "relative_index": 0,
                        "cells": [
                            {
                                "col_index": 1,
                                "value": {
                                    "default": "Old Footer",
                                    "standard": "Override Footer Standard",
                                    "daf": "Override Footer Daf",
                                },
                            }
                        ],
                    }
                ],
                "col_widths": {},
            }
        },
    }

    generator._merge_existing_overrides(layouts, old_data)
    preserved_notes = generator._merge_existing_overrides(layouts, old_data)

    assert preserved_notes == "User saved notes"
    sheet = layouts["Invoice"]

    hcell = next(c for c in sheet.header_rows[0].cells if c.col_index == 1)
    assert hcell.value == {
        "default": "New Value A1",
        "standard": "Override Standard",
        "daf": "Override Daf",
    }

    fcell = next(c for c in sheet.footer_rows[0].cells if c.col_index == 1)
    assert fcell.value == {
        "default": "New Footer 1",
        "standard": "Override Footer Standard",
        "daf": "Override Footer Daf",
    }


def test_generator_analyze_and_generate_in_memory(tmp_path):
    template_file = tmp_path / "MOCK_template.xlsx"
    create_valid_test_xlsx(template_file)
    
    generator = BlueprintGenerator()
    
    # Test analyze
    json_result_str = generator.analyze(str(template_file))
    json_data = json.loads(json_result_str)
    assert "MOCK_template.xlsx" in json_data["file_path"]
    assert "sheets" in json_data
    assert any(sheet["sheet_name"] == "Invoice" for sheet in json_data["sheets"])
    
    # Test generate in_memory
    bundle, template_json_data, template_xlsx_bytes = generator.generate(
        template_path=str(template_file),
        options=BlueprintGenerationOptions(pricing_mode="standard")
    )
    
    assert isinstance(bundle, dict)
    assert bundle["_meta"]["customer"] == "MOCK_TEMPLATE"
    assert bundle["_meta"]["pricing_mode"] == "standard"
    assert "table_info" in bundle
    
    assert isinstance(template_json_data, dict)
    assert "Invoice" in template_json_data["template_layout"]
    assert isinstance(template_xlsx_bytes, bytes)


def test_tabular_scanner_parent_header_override():
    from openpyxl import Workbook
    from core.blueprint_generator.internal.scanner.tabular_scanner import scan_columns
    
    wb = Workbook()
    ws = wb.active
    # Row 1 is header row
    ws.cell(row=1, column=1, value="Mark & No")
    # Row 1, column 2 has "Quantity(SF)" spanning cols 2 & 3
    ws.cell(row=1, column=2, value="Quantity(SF)")
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=3)
    
    # Children in Row 2
    ws.cell(row=2, column=2, value="PCS")
    ws.cell(row=2, column=3, value="SF")
    
    # Header row is 1, data row starts at 3
    # Use mapping config mapping Quantity(SF) to col_qty_sf to check override
    mapping_config = {
        "header_text_mappings": {
            "Quantity(SF)": "col_qty_sf"
        }
    }
    
    cols = scan_columns(ws, header_row=1, data_start_row=3, mapping_config=mapping_config)
    
    # Find mapped columns
    static_col = next(c for c in cols if c.col_index == 1)
    parent_col = next(c for c in cols if c.col_index == 2)
    
    assert static_col.id == "col_static"
    # Parent column ID must be overridden to col_qty_header instead of col_qty_sf
    assert parent_col.id == "col_qty_header"
    assert len(parent_col.children) == 2
    assert parent_col.children[0].id == "col_qty_pcs"
    assert parent_col.children[1].id == "col_qty_sf"


def test_tabular_scanner_skip_vertically_merged_columns_for_font_info():
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from core.blueprint_generator.internal.scanner.tabular_scanner import TabularScanner
    from core.blueprint_generator.internal.scanner.models.boundaries import ZoneBoundaries

    wb = Workbook()
    ws = wb.active

    # Column 1 has a vertically merged cell spanning row 1 (header) to row 2 (data)
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    
    # Set header font (Times New Roman, bold, size 12) for the merged cell
    header_font = Font(name="Times New Roman", size=12, bold=True)
    ws.cell(row=1, column=1).font = header_font
    
    # Column 2 is NOT merged, and has data font (Arial, regular, size 10)
    data_font = Font(name="Arial", size=10, bold=False)
    ws.cell(row=2, column=2).font = data_font

    scanner = TabularScanner()
    boundaries = ZoneBoundaries(
        header_row=1,
        data_start_row=2,
        footer_row=3,
        footer_end_row=3,
        max_col=2
    )

    # Scan to extract layout/fonts
    layout = scanner.scan_table(ws, boundaries)
    
    # Verify that data_font is Arial 10 (from column 2), NOT Times New Roman 12 (from the vertically merged column 1)
    assert layout.data_font["name"] == "Arial"
    assert layout.data_font["size"] == 10
    assert layout.data_font["bold"] is False

    # Verify that header_font is still Times New Roman 12
    assert layout.header_font["name"] == "Times New Roman"
    assert layout.header_font["size"] == 12
    assert layout.header_font["bold"] is True


def test_tabular_scanner_fails_fast_on_nested_mappings():
    import pytest
    from openpyxl import Workbook
    from core.blueprint_generator.internal.scanner.tabular_scanner import scan_columns
    ws = Workbook().active
    nested_config = {"header_text_mappings": {"mappings": {"PO": "col_po"}}}
    with pytest.raises(ValueError, match="Legacy nested 'mappings'"):
        scan_columns(ws, header_row=1, data_start_row=2, mapping_config=nested_config)


def test_tabular_scanner_single_row_merged_header_does_not_scan_data_row_as_children():
    from openpyxl import Workbook
    from core.blueprint_generator.internal.scanner.tabular_scanner import scan_columns

    wb = Workbook()
    ws = wb.active
    ws.cell(row=1, column=1, value="P.O. No")
    ws.cell(row=1, column=2, value="Description")
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=3)
    ws.cell(row=1, column=4, value="ITEM No")

    # Data row directly below single-row header (not matching L ... + LEATHER)
    ws.cell(row=2, column=1, value="PO-001")
    ws.cell(row=2, column=2, value="SOME RANDOM PRODUCT")
    ws.cell(row=2, column=3, value="EXTRA NOTE")
    ws.cell(row=2, column=4, value="ITEM-1")

    cols = scan_columns(ws, header_row=1, data_start_row=2)
    desc_col = next(c for c in cols if c.col_index == 2)
    assert desc_col.id == "col_desc"
    assert desc_col.colspan == 2
    assert desc_col.children == []


def test_tabular_scanner_detects_split_description_leather_pattern():
    from openpyxl import Workbook
    from core.blueprint_generator.internal.scanner.tabular_scanner import scan_columns

    wb = Workbook()
    ws = wb.active
    ws.cell(row=1, column=1, value="P.O. No")
    ws.cell(row=1, column=2, value="Description")
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=3)
    ws.cell(row=1, column=4, value="ITEM No")

    # First data row matches L <text> on left and LEATHER on right
    ws.cell(row=2, column=1, value="PT2N381/PT2NL17")
    ws.cell(row=2, column=2, value="L LEESWORTH BUFFALO DARK BROWN\nL LEESWORTH BUFFALO OCEAN U43809")
    ws.cell(row=2, column=3, value="BUFFALO LEATHER")
    ws.cell(row=2, column=4, value="140478/140491")

    cols = scan_columns(ws, header_row=1, data_start_row=2)
    desc_parent = next(c for c in cols if c.col_index == 2)
    assert desc_parent.id == "col_desc_header"
    assert desc_parent.colspan == 2
    assert desc_parent.show_child_headers is False
    assert [c.id for c in desc_parent.children] == ["col_desc", "col_leather_type"]
    assert [c.col_index for c in desc_parent.children] == [2, 3]


