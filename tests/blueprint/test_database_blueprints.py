# tests/test_database_blueprints.py
import os
import json
import pytest
from pathlib import Path
from typing import List, Optional
from core.database.db_manager import Blueprint, BlueprintTemplate
from core.invoice_generator.loaders import BlueprintLoader
from core.system_config import sys_config

def test_database_blueprint_resolution(db):
    # 1. Create mock configuration JSONs
    mock_config = {
        "_meta": {
            "config_version": "2.2_strict_mode",
            "customer": "DBTEST_KH",
            "description": "Mock Database Config for Testing"
        },
        "processing": {
            "sheets": ["Invoice"]
        }
    }
    
    mock_template_layout = {
        "fingerprint": {
            "source_file": "DBTEST_raw.xlsx"
        },
        "template_layout": {
            "Invoice": {
                "header_content": {}
            }
        }
    }
    
    # Simple valid minimal Excel file mock bytes
    mock_xlsx_bytes = b"PK\x03\x04MockExcelTemplateBinaryDataBytes"
    
    # 2. Save to database
    blueprint = Blueprint(
        customer_code="DBTEST",
        locale="KH",
        description="Database Resolution Test",
        config_json=mock_config,
        template_json=mock_template_layout
    )
    blueprint.template_binary = BlueprintTemplate(
        filename="DBTEST_KH.xlsx",
        xlsx_blob=mock_xlsx_bytes
    )
    db.add(blueprint)
    db.commit()
    
    try:
        # 3. Use BlueprintLoader with default bundled directory to trigger database lookup
        loader = BlueprintLoader(
            base_config_dir=sys_config.bundled_dir,
            base_template_dir=sys_config.bundled_dir
        )
        
        # 4. Load blueprint assets
        assets = loader.load_for_file("DBTEST25058.json")
        
        # 5. Verify assertions
        assert assets is not None, "Failed to resolve assets from database."
        assert assets.config_data is not None
        assert assets.template_xlsx_bytes is not None
        
        assert assets.config_data["_meta"]["customer"] == "DBTEST_KH"
        assert assets.config_data["_meta"]["description"] == "Mock Database Config for Testing"
        assert assets.template_xlsx_bytes == mock_xlsx_bytes
            
        variants = loader.load_all_variants("DBTEST25058.json")
        assert len(variants) == 1
        assert variants[0]["suffix"] == "_KH"
        assert variants[0]["config_data"] is not None
        assert variants[0]["template_xlsx_bytes"] == mock_xlsx_bytes
        
    finally:
        # Clean up temp files created during resolution
        temp_dir = sys_config.temp_uploads_dir / "runtime_blueprints" / "DBTEST_KH"
        if temp_dir.exists():
            import shutil
            shutil.rmtree(temp_dir)

def test_in_memory_blueprint_generation():
    import openpyxl
    from core.orchestrator import Orchestrator
    
    # 1. Create a dummy workbook template
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Invoice"
    ws["A1"] = "Customer: Test Client"
    ws["A2"] = "Address: 123 Street"
    ws["A3"] = "P.O. No."
    ws["B3"] = "Description"
    ws["C3"] = "Quantity"
    ws["D3"] = "Unit Price"
    ws["E3"] = "Amount"
    
    ws["A4"] = "PO-001"
    ws["B4"] = "Product A"
    ws["C4"] = 10
    ws["D4"] = 5.0
    ws["E4"] = "=C4*D4"
    
    ws["A5"] = "Total"
    ws["E5"] = "=SUM(E4)"
    
    ws["A6"] = "HS.CODE"
    ws["B6"] = "1234.56.78"
    
    temp_excel_path = sys_config.temp_uploads_dir / "test_gen_template.xlsx"
    sys_config.temp_uploads_dir.mkdir(parents=True, exist_ok=True)
    wb.save(temp_excel_path)
    
    try:
        # 2. Run Orchestrator.generate_blueprint_bundle
        orchestrator = Orchestrator()
        config_data, template_json_data, template_xlsx_bytes = orchestrator.generate_blueprint_bundle(
            template_path=temp_excel_path,
            custom_prefix="MEMTEST",
            runtime_mappings={
                "P.O. No.": "col_po",
                "Description": "col_desc",
                "Quantity": "col_qty_sf",
                "Unit Price": "col_unit_price",
                "Amount": "col_amount"
            },
            ignore_missing_description=True
        )
        
        # 3. Assert outputs are dicts/bytes and not saved to disk
        assert isinstance(config_data, dict)
        assert isinstance(template_json_data, dict)
        assert isinstance(template_xlsx_bytes, bytes)
        
        # Verify it didn't write files to persistent bundled_dir
        config_file = sys_config.bundled_dir / "MEMTEST" / "MEMTEST_KH_config.json"
        assert not config_file.exists()
        
        # Verify content has expected data
        assert config_data["_meta"]["customer"] == "MEMTEST"
        assert "Invoice" in template_json_data["template_layout"]
        
    finally:
        if temp_excel_path.exists():
            temp_excel_path.unlink()


def test_blueprint_repository_direct_methods(db):
    """
    Test BlueprintRepository methods directly to ensure they execute SQL/ORM operations correctly.
    """
    from core.database.repositories import BlueprintRepository
    
    repo = BlueprintRepository(db)
    
    # 1. Test save_blueprint
    config_data = {"_meta": {"customer": "REPO_TEST_KH", "description": "Unit testing repository"}}
    template_json = {"template_layout": {}}
    xlsx_bytes = b"PK\x03\x04MockBytes"
    
    blueprint = repo.save_blueprint(
        customer_code="REPO_TEST",
        locale="KH",
        config_data=config_data,
        template_json_data=template_json,
        xlsx_bytes=xlsx_bytes,
        filename="REPO_TEST_KH.xlsx"
    )
    assert blueprint.customer_code == "REPO_TEST"
    assert blueprint.locale == "KH"
    
    # 2. Test get_blueprint
    fetched = repo.get_blueprint("REPO_TEST", "KH")
    assert fetched is not None
    assert fetched.customer_code == "REPO_TEST"
    
    # 3. Test get_customer_variants
    variants = repo.get_customer_variants("REPO_TEST")
    assert len(variants) == 1
    assert variants[0].locale == "KH"
    
    # 4. Test get_all_blueprints
    all_blueprints = repo.get_all_blueprints()
    assert len(all_blueprints) >= 1
    
    # 5. Test delete_blueprint
    deleted = repo.delete_blueprint("REPO_TEST", "KH")
    assert deleted is True
    
    # Verify it was actually deleted
    assert repo.get_blueprint("REPO_TEST", "KH") is None


def test_resolver_with_mock_repository():
    """
    Test BlueprintLoader with a mock repository, proving it is decoupled
    and can run without an active SQLite database connection.
    """
    from core.database.db_manager import Blueprint, BlueprintTemplate
    
    # Define a mock repository class
    class MockBlueprintRepository:
        def __init__(self):
            # Pre-populate with dummy blueprint entity
            self.mock_blueprint = Blueprint(
                customer_code="MOCKCUST",
                locale="KH",
                config_json={"_meta": {"customer": "MOCKCUST_KH"}},
                template_json={"template_layout": {}}
            )
            self.mock_blueprint.template_binary = BlueprintTemplate(
                filename="MOCKCUST_KH.xlsx",
                xlsx_blob=b"MockData"
            )

        def get_blueprint(self, customer_code: str, locale: str = "KH") -> Optional[Blueprint]:
            if customer_code == "MOCKCUST" and locale == "KH":
                return self.mock_blueprint
            return None

        def get_customer_variants(self, customer_code: str) -> List[Blueprint]:
            if customer_code == "MOCKCUST":
                return [self.mock_blueprint]
            return []

    # Instantiate loader passing the Mock repository
    mock_repo = MockBlueprintRepository()
    loader = BlueprintLoader(repository=mock_repo)
    
    # Load assets (should match MOCKCUST)
    assets = loader.load_for_file("MOCKCUST25001.json")
    
    assert assets is not None
    assert assets.config_data["_meta"]["customer"] == "MOCKCUST_KH"
    assert assets.template_xlsx_bytes == b"MockData"
    
    # Load variants
    variants = loader.load_all_variants("MOCKCUST25001.json")
    assert len(variants) == 1
    assert variants[0]["suffix"] == "_KH"
    assert variants[0]["config_data"]["_meta"]["customer"] == "MOCKCUST_KH"


def test_get_global_mapping_config_reassembly(db, global_mappings_data):
    from core.database.db_manager import (
        GlobalMapColumn, GlobalMapColumnKeyword, GlobalMapSheet,
        get_global_mapping_config, save_global_mapping_config
    )
    
    # 1. Seed mapping tables explicitly (db fixture starts empty)
    save_global_mapping_config(global_mappings_data, db)
    assert db.query(GlobalMapColumn).count() > 0
    assert db.query(GlobalMapColumnKeyword).count() > 0
    assert db.query(GlobalMapSheet).count() > 0
    
    # 2. Call get_global_mapping_config to check correct reassembly
    config = get_global_mapping_config(db)
    
    # 3. Assert config dict was correctly reassembled
    assert "aggregation_sheets" in config
    assert "processed_tables_sheets" in config
    assert "shipping_header_map" in config
    assert "footer_label_mappings" in config
    
    # 4. Clear existing relational tables
    from core.database.db_manager import GlobalMapHeaderTextMapping, GlobalMapFooterLabelKeyword, GlobalMapFallbackStrategy
    db.query(GlobalMapSheet).delete()
    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapColumnKeyword).delete()
    db.query(GlobalMapColumn).delete()
    db.query(GlobalMapFooterLabelKeyword).delete()
    db.query(GlobalMapFallbackStrategy).delete()
    db.commit()
    
    # Manually invalidate cache since we bypassed save_global_mapping_config
    from core.utils.cache import mapping_cache
    mapping_cache.invalidate()

    # 5. Verify it returns empty structures when empty
    empty_config = get_global_mapping_config(db)
    assert empty_config.get("shipping_header_map") == {}

def test_save_global_mapping_config_upserts(db):
    from core.database.db_manager import (
        GlobalMapColumn, GlobalMapHeaderTextMapping, GlobalMapSheet,
        get_global_mapping_config, save_global_mapping_config
    )
    
    # 1. Clear existing tables
    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapColumn).delete()
    db.query(GlobalMapSheet).delete()
    db.commit()
    
    # 2. Define custom mapping configuration
    custom_config = {
        "aggregation_sheets": ["my_invoice"],
        "processed_tables_sheets": ["my_pl"],
        "sheet_name_mappings": {"mappings": {}},
        "shipping_header_map": {
            "col_po": {"keywords": ["my_po"], "format": "@"}
        },
        "header_text_mappings": {"Purchase Order": "col_po"},
        "footer_label_mappings": {"keywords": ["MY TOTAL"]},
        "fallback_strategies": {"my_strategy": True}
    }
    
    # 3. Save to database
    save_global_mapping_config(custom_config, db)
    
    # 4. Assert values are in individual tables
    cols = db.query(GlobalMapColumn).all()
    assert len(cols) == 1
    assert cols[0].col_id == "col_po"
    assert cols[0].excel_format == "@"
    
    overrides = db.query(GlobalMapHeaderTextMapping).all()
    assert len(overrides) == 1
    assert overrides[0].raw_text == "Purchase Order"
    assert overrides[0].canonical_col_id == "col_po"
    
    # Assert values in global_map_sheets
    sheets = db.query(GlobalMapSheet).all()
    assert len(sheets) == 2
    sheet_names = {s.sheet_name for s in sheets}
    assert "my_invoice" in sheet_names
    assert "my_pl" in sheet_names
    
    invoice_row = db.query(GlobalMapSheet).filter(GlobalMapSheet.sheet_name == "my_invoice").first()
    assert invoice_row.processing_type == "aggregation"
    
    # 5. Read back and assert dict matches
    config = get_global_mapping_config(db)
    assert "my_invoice" in config["aggregation_sheets"]
    assert "my_pl" in config["processed_tables_sheets"]
    assert config["shipping_header_map"]["col_po"]["keywords"] == ["my_po"]
    assert config["header_text_mappings"] == {"Purchase Order": "col_po"}

def test_mapping_foreign_key_constraint(db):
    from core.database.db_manager import GlobalMapColumn, GlobalMapHeaderTextMapping
    from sqlalchemy.exc import IntegrityError
    
    # 1. Clear tables
    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapColumn).delete()
    db.commit()
    
    # 2. Add an override pointing to a non-existent column
    # This should fail because canonical_col_id doesn't exist in global_map_columns
    override = GlobalMapHeaderTextMapping(raw_text="Bad Header", canonical_col_id="non_existent_col")
    db.add(override)
    
    with pytest.raises(IntegrityError):
        db.commit()
    db.rollback()

def test_mapping_cascade_delete(db):
    from core.database.db_manager import (
        GlobalMapColumn, GlobalMapColumnKeyword, GlobalMapHeaderTextMapping
    )
    
    # 1. Clear tables
    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapColumnKeyword).delete()
    db.query(GlobalMapColumn).delete()
    db.commit()
    
    # 2. Add column, keyword, and override
    col = GlobalMapColumn(col_id="col_test", excel_format="@")
    db.add(col)
    db.commit()
    
    db.add(GlobalMapColumnKeyword(col_id="col_test", keyword="test_kw"))
    db.add(GlobalMapHeaderTextMapping(raw_text="Test Override", canonical_col_id="col_test"))
    db.commit()
    
    assert db.query(GlobalMapColumnKeyword).count() == 1
    assert db.query(GlobalMapHeaderTextMapping).count() == 1
    
    # 3. Delete parent column and verify cascade delete
    db.delete(col)
    db.commit()
    
    assert db.query(GlobalMapColumnKeyword).count() == 0
    assert db.query(GlobalMapHeaderTextMapping).count() == 0


def test_mapping_service_get_and_update(db):
    from core.services.mapping_service import MappingService
    from core.database.db_manager import (
        GlobalMapColumn, GlobalMapColumnKeyword, GlobalMapSheet,
        GlobalMapFooterLabelKeyword, GlobalMapHeaderTextMapping
    )

    # Clean tables first
    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapSheet).delete()
    db.query(GlobalMapColumnKeyword).delete()
    db.query(GlobalMapColumn).delete()
    db.query(GlobalMapFooterLabelKeyword).delete()
    db.commit()

    service = MappingService(db)

    # 1. Test shipping_header_map updates
    service.update_mappings("shipping_header_map", {"po": "col_po", "item": "col_item"})
    
    # Assert database state
    assert db.query(GlobalMapColumn).count() == 2
    assert db.query(GlobalMapColumnKeyword).count() == 2
    
    kws = service.get_mappings("shipping_header_map")
    assert kws == {"po": "col_po", "item": "col_item"}

    # Update with delta (keep po, remove item, add qty)
    service.update_mappings("shipping_header_map", {"po": "col_po", "qty": "col_qty_pcs"})
    assert db.query(GlobalMapColumnKeyword).count() == 2
    
    # Verify exact keyword records
    db_kws = {kw.keyword: kw.col_id for kw in db.query(GlobalMapColumnKeyword).all()}
    assert "item" not in db_kws
    assert db_kws["po"] == "col_po"
    assert db_kws["qty"] == "col_qty_pcs"

    # Reassign keyword to another column (reassign 'po' to 'col_item' and 'qty' to 'col_po')
    service.update_mappings("shipping_header_map", {"po": "col_item", "qty": "col_po"})
    db_kws = {kw.keyword: kw.col_id for kw in db.query(GlobalMapColumnKeyword).all()}
    assert db_kws["po"] == "col_item"
    assert db_kws["qty"] == "col_po"

    # Test nested dict format: {col_id: {'keywords': [...]}}
    service.update_mappings("shipping_header_map", {
        "col_order": {"keywords": ["po", "order_id"]},
        "col_price": {"keywords": ["unit_price", "rate"]}
    })
    db_kws = {kw.keyword: kw.col_id for kw in db.query(GlobalMapColumnKeyword).all()}
    assert db_kws["po"] == "col_order"
    assert db_kws["order_id"] == "col_order"
    assert db_kws["unit_price"] == "col_price"
    assert db_kws["rate"] == "col_price"
    assert "qty" not in db_kws

    # 2. Test footer_label_mappings delta
    service.update_mappings("footer_label_mappings", {"TOTAL": "Footer Keyword", "SUBTOTAL": "Footer Keyword"})
    assert db.query(GlobalMapFooterLabelKeyword).count() == 2
    assert {f.keyword for f in db.query(GlobalMapFooterLabelKeyword).all()} == {"TOTAL", "SUBTOTAL"}

    service.update_mappings("footer_label_mappings", {"TOTAL": "Footer Keyword", "GRAND TOTAL": "Footer Keyword"})
    assert db.query(GlobalMapFooterLabelKeyword).count() == 2
    assert {f.keyword for f in db.query(GlobalMapFooterLabelKeyword).all()} == {"TOTAL", "GRAND TOTAL"}

    # 3. Test sheet mappings / sheet classifications delta
    service.update_mappings("sheet_mappings", {"inv": "aggregation", "pl": "processed_tables"})
    assert db.query(GlobalMapSheet).count() == 2
    
    sheets = {s.sheet_name: s.processing_type for s in db.query(GlobalMapSheet).all()}
    assert sheets["inv"] == "aggregation"
    assert sheets["pl"] == "processed_tables"

    service.update_mappings("sheet_mappings", {"inv": "processed_tables", "packing": "processed_tables"})
    assert db.query(GlobalMapSheet).count() == 2
    sheets = {s.sheet_name: s.processing_type for s in db.query(GlobalMapSheet).all()}
    assert "pl" not in sheets
    assert sheets["inv"] == "processed_tables"
    assert sheets["packing"] == "processed_tables"

    # 4. Test header_text_mappings overrides delta
    service.update_mappings("header_text_mappings", {"P.O.": "col_po", "Item No": "col_item"})
    assert db.query(GlobalMapHeaderTextMapping).count() == 2

    service.update_mappings("header_text_mappings", {"P.O.": "col_qty_pcs", "Description": "col_desc"})
    assert db.query(GlobalMapHeaderTextMapping).count() == 2
    overrides = {o.raw_text: o.canonical_col_id for o in db.query(GlobalMapHeaderTextMapping).all()}
    assert "Item No" not in overrides
    assert overrides["P.O."] == "col_qty_pcs"
    assert overrides["Description"] == "col_desc"


def test_mapping_service_crud_and_delta(db):
    """
    Verify mapping service CRUD and delta operations, including reassigning keywords across columns
    in flat and nested formats without UniqueConstraint failures.
    """
    from core.services.mapping_service import MappingService
    from core.database.models.global_map import GlobalMapColumn, GlobalMapColumnKeyword

    # Clear tables
    db.query(GlobalMapColumnKeyword).delete()
    db.query(GlobalMapColumn).delete()
    db.commit()

    service = MappingService(db)

    # 1. Initial flat creation
    service.update_mappings("shipping_header_map", {"keyword_a": "col_1", "keyword_b": "col_2"})
    assert db.query(GlobalMapColumnKeyword).count() == 2

    # 2. Reassign keyword_a from col_1 to col_2, and move keyword_b from col_2 to col_1
    service.update_mappings("shipping_header_map", {"keyword_a": "col_2", "keyword_b": "col_1"})
    kws = {kw.keyword: kw.col_id for kw in db.query(GlobalMapColumnKeyword).all()}
    assert kws["keyword_a"] == "col_2"
    assert kws["keyword_b"] == "col_1"

    # 3. Update using nested structure and move keyword_a to col_3
    service.update_mappings("shipping_header_map", {
        "col_3": {"keywords": ["keyword_a", "keyword_c"]},
        "col_1": {"keywords": ["keyword_b"]}
    })
    kws = {kw.keyword: kw.col_id for kw in db.query(GlobalMapColumnKeyword).all()}
    assert kws["keyword_a"] == "col_3"
    assert kws["keyword_c"] == "col_3"
    assert kws["keyword_b"] == "col_1"


def test_mapping_config_cache(db):
    """
    Verify get_global_mapping_config utilizes mapping_cache,
    and save_global_mapping_config/update_mappings invalidates it.
    """
    from core.database.db_manager import get_global_mapping_config, save_global_mapping_config
    from core.utils.cache import mapping_cache
    from core.services.mapping_service import MappingService

    # 1. Invalidate cache to start fresh
    mapping_cache.invalidate()

    # 2. Fetch config and assert cache is populated
    config_1 = get_global_mapping_config(db)
    cached_val = mapping_cache.get()
    assert cached_val is not None
    assert cached_val == config_1

    # 3. Manually modify cache to prove caching is used
    spy_config = {"fake_key": "fake_value"}
    mapping_cache.set(spy_config)
    config_cached = get_global_mapping_config(db)
    assert config_cached == spy_config

    # 4. Save mapping config and verify cache is invalidated
    save_global_mapping_config(config_1, db)
    assert mapping_cache.get() is None

    # 5. Load again to repopulate cache
    config_2 = get_global_mapping_config(db)
    assert mapping_cache.get() == config_2

    # 6. Call mapping_service.update_mappings and verify cache is invalidated and then repopulated with updated data
    service = MappingService(db)
    service.update_mappings("footer_label_mappings", {"TEST_TOTAL": "Footer Keyword"})
    updated_cached = mapping_cache.get()
    assert updated_cached is not None
    assert "TEST_TOTAL" in updated_cached.get("footer_label_mappings", {}).get("keywords", [])


def test_blueprint_service_operations(db):
    """
    Verify BlueprintService operations (list, view, update cell, update notes, delete).
    """
    from core.services.blueprint_service import BlueprintService
    from core.database.db_manager import Blueprint, BlueprintTemplate

    # Setup initial mock data in db
    mock_config = {
        "_meta": {
            "config_version": "2.2_strict_mode",
            "customer": "SERVTEST_KH",
            "description": "Mock Database Config"
        },
        "layout_bundle": {
            "Invoice": {
                "data_flow": {
                    "mappings": {
                        "col_desc": {"fallback": "INV LEATHER"}
                    }
                }
            },
            "Packing list": {
                "data_flow": {
                    "mappings": {
                        "col_desc": {"fallback": "COW LEATHER"}
                    }
                }
            }
        },
        "table_info": {
            "title": "Invoice",
            "fallback_description": "STALE VALUE"
        }
    }
    mock_template_layout = {
        "fingerprint": {
            "source_file": "SERVTEST_raw.xlsx"
        },
        "template_layout": {
            "Invoice": {
                "header_rows": [
                    {
                        "relative_index": 0,
                        "height": 20.0,
                        "cells": [
                            {
                                "col_index": 1,
                                "value": "Address"
                            }
                        ]
                    }
                ],
                "footer_rows": [],
                "col_widths": {}
            }
        }
    }
    
    blueprint = Blueprint(
        customer_code="SERVTEST",
        locale="KH",
        description="Service Ops Test",
        config_json=mock_config,
        template_json=mock_template_layout
    )
    blueprint.template_binary = BlueprintTemplate(
        filename="SERVTEST_KH.xlsx",
        xlsx_blob=b"MockData"
    )
    db.add(blueprint)
    db.commit()

    service = BlueprintService(db)

    # 1. Test listing
    listed = service.list_blueprints()
    found = [x for x in listed if x["customer_code"] == "SERVTEST"]
    assert len(found) == 1
    assert found[0]["source_file"] == "SERVTEST_raw.xlsx"

    # 2. Test view
    view_data = service.view_blueprint("SERVTEST", "KH")
    assert view_data is not None
    assert "template_layout" in view_data
    assert view_data["table_info"]["title"] == "Invoice"
    assert view_data["table_info"]["fallback_description"] == "COW LEATHER"

    # 3. Test cell update
    success = service.update_blueprint_cell("SERVTEST", "KH", "Invoice", "A1", {"default": "New Address"})
    assert success is True
    updated_view = service.view_blueprint("SERVTEST", "KH")
    sheet = updated_view["template_layout"]["Invoice"]
    row0 = next(r for r in sheet["header_rows"] if r["relative_index"] == 0)
    cell_a1 = next(c for c in row0["cells"] if c["col_index"] == 1)
    assert cell_a1["value"] == "New Address"

    # 4. Test notes update
    success = service.update_blueprint_notes("SERVTEST", "KH", "This is a test note")
    assert success is True
    updated_view = service.view_blueprint("SERVTEST", "KH")
    assert updated_view["notes"] == "This is a test note"

    # 5. Test delete
    success = service.delete_blueprint("SERVTEST", "KH")
    assert success is True
    assert service.view_blueprint("SERVTEST", "KH") is None


def test_mapping_service_whitespace_handling(db):
    """
    Verify mapping updates safely strip leading/trailing whitespaces and ignore empty keys.
    """
    from core.services.mapping_service import MappingService
    from core.database.db_manager import (
        GlobalMapColumn, GlobalMapColumnKeyword, GlobalMapSheet,
        GlobalMapFooterLabelKeyword, GlobalMapHeaderTextMapping
    )

    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapSheet).delete()
    db.query(GlobalMapColumnKeyword).delete()
    db.query(GlobalMapColumn).delete()
    db.query(GlobalMapFooterLabelKeyword).delete()
    db.commit()

    service = MappingService(db)

    # 1. footer_label_mappings with whitespace and empty/ignored keys
    service.update_mappings("footer_label_mappings", {
        "  TOTAL  ": "Footer Keyword",
        "": "Footer Keyword",
        "   ": "Footer Keyword",
        "keywords": "Footer Keyword",
        "SUBTOTAL ": "Footer Keyword"
    })
    footers = {f.keyword for f in db.query(GlobalMapFooterLabelKeyword).all()}
    assert footers == {"TOTAL", "SUBTOTAL"}

    # 2. sheet_mappings with whitespace and empty strings
    service.update_mappings("sheet_mappings", {
        " Invoice ": " aggregation ",
        "  ": " processed_tables ",
        "Packing List  ": "processed_tables"
    })
    sheets = {s.sheet_name: s.processing_type for s in db.query(GlobalMapSheet).all()}
    assert sheets == {"Invoice": "aggregation", "Packing List": "processed_tables"}

    # 3. header_text_mappings with whitespace and empty strings
    service.update_mappings("header_text_mappings", {
        " P.O. No ": " col_po ",
        "   ": "col_po",
        "Item ": "  ",
        " Description  ": "col_desc"
    })
    overrides = {o.raw_text: o.canonical_col_id for o in db.query(GlobalMapHeaderTextMapping).all()}
    assert overrides == {"P.O. No": "col_po", "Description": "col_desc"}

    # 4. shipping_header_map with whitespace
    service.update_mappings("shipping_header_map", {
        " col_po ": {"keywords": [" po_num ", "  ", "purchase_order "]},
        " col_item ": [" item_no ", ""]
    })
    db_kws = {(kw.col_id, kw.keyword) for kw in db.query(GlobalMapColumnKeyword).all()}
    assert ("col_po", "po_num") in db_kws
    assert ("col_po", "purchase_order") in db_kws
    assert ("col_item", "item_no") in db_kws
    assert len(db_kws) == 3


def test_mapping_shared_keywords_and_reassignment(db):
    """
    Verify keywords can be shared across or migrated between columns safely.
    """
    from core.services.mapping_service import MappingService
    from core.database.db_manager import (
        GlobalMapColumn, GlobalMapColumnKeyword, GlobalMapHeaderTextMapping
    )

    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapColumnKeyword).delete()
    db.query(GlobalMapColumn).delete()
    db.commit()

    service = MappingService(db)

    # Initial mapping with shared / distinct keywords
    service.update_mappings("shipping_header_map", {
        "col_po": {"keywords": ["po", "order_id"]},
        "col_ref": {"keywords": ["ref_no", "order_ref"]}
    })
    assert db.query(GlobalMapColumnKeyword).count() == 4

    # Move 'order_id' from col_po to col_ref and add new keyword
    service.update_mappings("shipping_header_map", {
        "col_po": {"keywords": ["po"]},
        "col_ref": {"keywords": ["ref_no", "order_ref", "order_id"]}
    })
    kws = {kw.keyword: kw.col_id for kw in db.query(GlobalMapColumnKeyword).all()}
    assert kws["order_id"] == "col_ref"
    assert kws["po"] == "col_po"
    assert len(kws) == 4


def test_in_memory_state_reload_purges_zombies(db):
    """
    Verify target header map, alias lookup, and ColumnRegistry purge old/zombie aliases after mapping update.
    """
    from core.services.mapping_service import MappingService
    from core.data_parser.config import load_target_headers_map
    from core.data_parser.sheet_parser import get_alias_lookup
    from core.blueprint_generator.column_registry import ColumnRegistry
    from core.database.db_manager import (
        GlobalMapColumn, GlobalMapColumnKeyword, GlobalMapHeaderTextMapping
    )

    db.query(GlobalMapHeaderTextMapping).delete()
    db.query(GlobalMapColumnKeyword).delete()
    db.query(GlobalMapColumn).delete()
    db.commit()

    service = MappingService(db)

    # Step 1: Initial mapping update with an alias
    service.update_mappings("header_text_mappings", {"OLD_PO_ALIAS": "col_po"})
    service.update_mappings("shipping_header_map", {"col_po": {"keywords": ["old_kw_po"]}})

    # Verify initial state
    assert "OLD_PO_ALIAS" in load_target_headers_map(db).get("col_po", [])
    assert "old_kw_po" in load_target_headers_map(db).get("col_po", [])
    assert "OLD_KW_PO" in get_alias_lookup()
    assert "old_kw_po" in ColumnRegistry.from_db(db).columns["col_po"].keywords

    # Step 2: Replace mappings completely with new aliases/keywords
    service.update_mappings("header_text_mappings", {"NEW_PO_ALIAS": "col_po"})
    service.update_mappings("shipping_header_map", {"col_po": {"keywords": ["new_kw_po"]}})

    # Verify old aliases are PURGED (no zombies) and new ones present
    po_headers = load_target_headers_map(db).get("col_po", [])
    alias_lookup = get_alias_lookup()
    assert "OLD_PO_ALIAS" not in po_headers, "Zombie alias OLD_PO_ALIAS was not purged!"
    assert "old_kw_po" not in po_headers, "Zombie keyword old_kw_po was not purged!"
    assert "OLD_PO_ALIAS" not in alias_lookup
    assert "OLD_KW_PO" not in alias_lookup
    assert "NEW_PO_ALIAS" in po_headers
    assert "new_kw_po" in po_headers
    assert "NEW_PO_ALIAS" in alias_lookup

    # Verify ColumnRegistry is also rebuilt without zombie keywords
    registry = ColumnRegistry.from_db(db)
    assert "old_kw_po" not in registry.columns["col_po"].keywords
    assert "new_kw_po" in registry.columns["col_po"].keywords


def test_mapping_cache_isolates_callers_from_in_place_mutation(db):
    from core.blueprint_generator.column_registry import ColumnRegistry
    from core.blueprint_generator.generator import BlueprintGenerator
    from core.database.db_manager import get_global_mapping_config
    from core.utils.cache import mapping_cache

    cfg = get_global_mapping_config(db)
    cfg["ignore_missing_description"] = True
    cfg.setdefault("header_text_mappings", {})["MUTATED_HEADER"] = "col_mutated_leak"

    fresh_cached = mapping_cache.get()
    assert fresh_cached is not None
    assert "ignore_missing_description" not in fresh_cached
    assert "MUTATED_HEADER" not in fresh_cached.get("header_text_mappings", {})

    prepared = BlueprintGenerator()._prepare_mapping_config(
        runtime_mappings={"TEMP_CUSTOM_HDR": "col_temp_custom"},
        ignore_missing_description=True,
    )
    assert "TEMP_CUSTOM_HDR" in prepared["header_text_mappings"]

    fresh_after = get_global_mapping_config(db)
    assert "TEMP_CUSTOM_HDR" not in fresh_after.get("header_text_mappings", {})
    assert "col_temp_custom" not in ColumnRegistry.from_db(db).columns


def test_column_registry_reflects_same_count_and_format_changes():
    from core.blueprint_generator.column_registry import ColumnRegistry

    cfg_a = {
        "header_text_mappings": {"HeaderA": "col_custom_a"},
        "shipping_header_map": {
            "col_po": {"keywords": ["po_alpha"], "format": "@", "width": 28.0}
        },
    }
    cfg_b = {
        "header_text_mappings": {"HeaderB": "col_custom_b"},
        "shipping_header_map": {
            "col_po": {"keywords": ["po_alpha"], "format": "0.00", "width": 42.0}
        },
    }

    reg_a = ColumnRegistry.from_mapping_config(cfg_a)
    reg_b = ColumnRegistry.from_mapping_config(cfg_b)

    assert "col_custom_a" in reg_a.columns
    assert "col_custom_b" not in reg_a.columns
    assert "col_custom_b" in reg_b.columns
    assert "col_custom_a" not in reg_b.columns
    assert reg_b.get_format_for_id("col_po") == "0.00"
    assert reg_b.columns["col_po"].width == 42.0


def test_save_global_mapping_config_fails_fast_on_nested_mappings(db):
    import pytest
    from core.database.repositories.global_map_repository import save_global_mapping_config
    invalid_config = {"header_text_mappings": {"mappings": {"PO": "col_po"}}}
    with pytest.raises(ValueError, match="Legacy nested 'mappings'"):
        save_global_mapping_config(invalid_config, db)
