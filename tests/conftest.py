import copy
import json
import logging
import os
from pathlib import Path
import shutil
import sys
import tempfile
from typing import Optional
import pytest

from core.models.invoice_document import InvoiceDocument
from core.invoice_generator.models.config import ClientConfigBundle

_PYTEST_TMP_ROOT: Optional[Path] = None


def pytest_configure(config):
    """Isolate all runtime AppData paths (logs, uploads, processed, output, sqlite) away from real %LOCALAPPDATA%."""
    global _PYTEST_TMP_ROOT
    _PYTEST_TMP_ROOT = Path(tempfile.mkdtemp(prefix="pytest_vue_invoice_"))
    os.environ["RUN_LOG_DIR"] = str(_PYTEST_TMP_ROOT / "run_log")
    os.environ["TEMP_UPLOADS_DIR"] = str(_PYTEST_TMP_ROOT / "temp_uploads")
    os.environ["PROCESSED_DIR"] = str(_PYTEST_TMP_ROOT / "processed")
    os.environ["OUTPUT_DIR"] = str(_PYTEST_TMP_ROOT / "generated")
    os.environ["SQLITE_DB_PATH"] = str(_PYTEST_TMP_ROOT / "db" / "pytest_session.db")


def pytest_unconfigure(config):
    """Release DB/logging file handles and remove the temporary pytest runtime directory."""
    global _PYTEST_TMP_ROOT
    if "core.database.session" in sys.modules:
        sys.modules["core.database.session"].engine.dispose()
    logging.shutdown()
    if _PYTEST_TMP_ROOT is not None:
        shutil.rmtree(_PYTEST_TMP_ROOT, ignore_errors=True)
        _PYTEST_TMP_ROOT = None

FIXTURES_DIR = Path(__file__).parent / "fixtures"
INVOICES_DIR = FIXTURES_DIR / "invoices"
BLUEPRINTS_DIR = FIXTURES_DIR / "blueprints"
SHIPPING_LISTS_DIR = FIXTURES_DIR / "shipping_lists"
TEMPLATES_DIR = FIXTURES_DIR / "templates"
GLOBAL_MAPPINGS_PATH = FIXTURES_DIR / "global_mappings.json"


@pytest.fixture(scope="session", autouse=True)
def _init_isolated_session_db():
    """Initialize the isolated temp session SQLite DB and seed deterministic global mappings."""
    import core.database.db_manager as db_manager
    from core.utils.cache import mapping_cache

    db_manager.init_db()
    baseline_mappings = json.loads(GLOBAL_MAPPINGS_PATH.read_text(encoding="utf-8"))
    db_manager.save_global_mapping_config(baseline_mappings)
    mapping_cache.invalidate()


@pytest.fixture
def global_mappings_data() -> dict:
    """Provides baseline global mapping config from tests/fixtures/global_mappings.json."""
    return json.loads(GLOBAL_MAPPINGS_PATH.read_text(encoding="utf-8"))


@pytest.fixture
def db(monkeypatch):
    """Provides an isolated, empty in-memory SQLite session with foreign keys enabled."""
    from sqlalchemy import create_engine, event
    from sqlalchemy.orm import sessionmaker
    from sqlalchemy.pool import StaticPool

    import core.database.db_manager as db_manager
    import core.database.session as db_session
    import core.database.repositories.global_map_repository as global_map_repo
    import core.data_parser.config as parser_config
    from core.blueprint_generator.column_registry import ColumnRegistry
    from core.utils.cache import mapping_cache

    test_engine = create_engine(
        "sqlite:///:memory:",
        connect_args={"check_same_thread": False},
        poolclass=StaticPool,
    )

    @event.listens_for(test_engine, "connect")
    def _set_sqlite_pragma(dbapi_connection, _connection_record):
        cursor = dbapi_connection.cursor()
        cursor.execute("PRAGMA foreign_keys=ON")
        cursor.close()

    db_manager.Base.metadata.create_all(bind=test_engine)
    TestSessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=test_engine)

    monkeypatch.setattr(db_session, "engine", test_engine)
    monkeypatch.setattr(db_session, "SessionLocal", TestSessionLocal)
    monkeypatch.setattr(db_manager, "engine", test_engine)
    monkeypatch.setattr(db_manager, "SessionLocal", TestSessionLocal)
    monkeypatch.setattr(global_map_repo, "SessionLocal", TestSessionLocal)

    # Snapshot mutable global mapping state so tests calling reload_dynamic_state() cannot leak
    saved_target_headers = copy.deepcopy(parser_config.TARGET_HEADERS_MAP)
    saved_mappings_loaded = parser_config._mappings_loaded
    saved_bp_columns = copy.deepcopy(ColumnRegistry.COLUMNS)
    saved_bp_sig = ColumnRegistry._loaded_config_sig
    saved_bp_index = copy.deepcopy(ColumnRegistry._KEYWORD_INDEX)
    mapping_cache.invalidate()

    session = TestSessionLocal()
    try:
        yield session
    finally:
        session.rollback()
        session.close()
        test_engine.dispose()
        mapping_cache.invalidate()
        parser_config.TARGET_HEADERS_MAP.clear()
        parser_config.TARGET_HEADERS_MAP.update(saved_target_headers)
        parser_config._mappings_loaded = saved_mappings_loaded
        if "core.data_parser.sheet_parser" in sys.modules:
            sys.modules["core.data_parser.sheet_parser"].refresh_alias_lookup()
        ColumnRegistry.COLUMNS = saved_bp_columns
        ColumnRegistry._loaded_config_sig = saved_bp_sig
        ColumnRegistry._KEYWORD_INDEX = saved_bp_index


@pytest.fixture
def golden_invoice() -> InvoiceDocument:
    """Provides a fresh, validated InvoiceDocument model for each test."""
    path = INVOICES_DIR / "golden_invoice.json"
    return InvoiceDocument.model_validate_json(path.read_text(encoding="utf-8"))


@pytest.fixture
def kh_config_bundle() -> ClientConfigBundle:
    """Provides a validated ClientConfigBundle model from test_KH_config.json."""
    path = BLUEPRINTS_DIR / "test_KH_config.json"
    return ClientConfigBundle.model_validate_json(path.read_text(encoding="utf-8"))


@pytest.fixture
def kh_template() -> dict:
    """Provides the raw template layout dictionary from test_KH_template.json."""
    path = BLUEPRINTS_DIR / "test_KH_template.json"
    return json.loads(path.read_text(encoding="utf-8"))


@pytest.fixture
def sample_shipping_list_path(tmp_path: Path) -> Path:
    """Copies tests/fixtures/shipping_lists/JF25057.xlsx into a temp folder for isolated test runs."""
    src = SHIPPING_LISTS_DIR / "JF25057.xlsx"
    dst = tmp_path / src.name
    shutil.copy2(src, dst)
    return dst


@pytest.fixture
def canonical_template_path(tmp_path: Path) -> Path:
    """Copies tests/fixtures/templates/INV&PL CLW26041 DAF(2)(1).xlsx into a temp folder for isolated test runs."""
    src = TEMPLATES_DIR / "INV&PL CLW26041 DAF(2)(1).xlsx"
    dst = tmp_path / src.name
    shutil.copy2(src, dst)
    return dst


@pytest.fixture
def jf_bundle_config_data() -> dict:
    """Provides raw config dict from tests/fixtures/blueprints/JF_bundle_config.json."""
    path = BLUEPRINTS_DIR / "JF_bundle_config.json"
    return json.loads(path.read_text(encoding="utf-8"))


@pytest.fixture
def master_config_data() -> dict:
    """Provides raw config dict from tests/fixtures/blueprints/master_config.json."""
    path = BLUEPRINTS_DIR / "master_config.json"
    return json.loads(path.read_text(encoding="utf-8"))
