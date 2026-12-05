from sqlalchemy import text

import core.database.db_manager as db_manager
import core.database.repositories.global_map_repository as global_map_repo
import core.database.session as db_session
from core.blueprint_generator.column_registry import ColumnRegistry
from core.data_parser.config import load_target_headers_map
from core.database.models.system import SystemSetting
from core.services.mapping_service import MappingService
from core.system_config import sys_config


def test_db_fixture_uses_in_memory_sqlite_and_patches_session_local(db):
    bind = db.get_bind()
    assert bind.url.database == ":memory:"
    assert bind is db_session.engine
    assert bind is db_manager.engine

    db.add(SystemSetting(key="fixture_probe", value_json='"ok"'))
    db.commit()

    for session_factory in (
        db_session.SessionLocal,
        db_manager.SessionLocal,
        global_map_repo.SessionLocal,
    ):
        probe_session = session_factory()
        try:
            assert probe_session.get_bind() is bind
            assert str(probe_session.get_bind().url) != f"sqlite:///{sys_config.sqlite_db_path}"
            row = probe_session.query(SystemSetting).filter_by(key="fixture_probe").first()
            assert row is not None
            assert row.value_json == '"ok"'
        finally:
            probe_session.close()


def test_db_fixture_enforces_foreign_keys(db):
    fk_enabled = db.execute(text("PRAGMA foreign_keys")).scalar()
    assert fk_enabled == 1


def test_db_fixture_starts_empty_and_isolates_between_tests_write(db):
    assert db.query(SystemSetting).count() == 0
    db.add(SystemSetting(key="isolation_leak_check", value_json='"leaked"'))
    db.commit()
    assert db.query(SystemSetting).count() == 1


def test_db_fixture_starts_empty_and_isolates_between_tests_read(db):
    assert db.query(SystemSetting).count() == 0


def test_db_fixture_restores_global_mapping_state_write(db):
    service = MappingService(db)
    service.update_mappings("shipping_header_map", {"col_po": {"keywords": ["__fixture_zombie_kw__"]}})
    assert "__fixture_zombie_kw__" in load_target_headers_map(db).get("col_po", [])
    assert "__fixture_zombie_kw__" in ColumnRegistry.from_db(db).columns["col_po"].keywords


def test_db_fixture_restores_global_mapping_state_verify():
    assert "__fixture_zombie_kw__" not in load_target_headers_map().get("col_po", [])
    assert "__fixture_zombie_kw__" not in ColumnRegistry.from_db().columns["col_po"].keywords
