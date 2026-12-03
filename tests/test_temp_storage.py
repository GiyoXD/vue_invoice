import json
import os
from pathlib import Path
from unittest.mock import MagicMock

import pytest

from api.routers.upload import get_source_folder
from core.services.shipment import ShipmentService
from core.system_config import PROJECT_ROOT, sys_config
from core.utils.storage import TempFileStorage


def _set_file_age(path: Path, now: float, age_seconds: float) -> None:
    mtime = now - age_seconds
    os.utime(path, (mtime, mtime))


def test_temp_uploads_dir_defaults_to_localappdata_and_xdg_fallback(monkeypatch, tmp_path):
    monkeypatch.delenv("TEMP_UPLOADS_DIR", raising=False)

    local_app_data = tmp_path / "LocalAppData"
    monkeypatch.setenv("LOCALAPPDATA", str(local_app_data))
    monkeypatch.delenv("XDG_DATA_HOME", raising=False)
    assert sys_config.temp_uploads_dir == (local_app_data / "VueInvoiceManager" / "temp_uploads").resolve()

    monkeypatch.delenv("LOCALAPPDATA", raising=False)
    xdg_data = tmp_path / "XdgData"
    monkeypatch.setenv("XDG_DATA_HOME", str(xdg_data))
    assert sys_config.temp_uploads_dir == (xdg_data / "VueInvoiceManager" / "temp_uploads").resolve()


def test_temp_uploads_dir_override_and_split_subdirs(monkeypatch, tmp_path):
    custom_temp = tmp_path / "custom_temp"
    monkeypatch.setenv("TEMP_UPLOADS_DIR", str(custom_temp))

    assert sys_config.temp_uploads_dir == custom_temp.resolve()
    assert sys_config.invoice_uploads_dir == custom_temp.resolve() / "invoice"
    assert sys_config.blueprint_uploads_dir == custom_temp.resolve() / "blueprint"
    assert sys_config.invoice_uploads_dir != sys_config.blueprint_uploads_dir


def test_processed_dir_default_and_override(monkeypatch, tmp_path):
    monkeypatch.delenv("PROCESSED_DIR", raising=False)
    local_app_data = tmp_path / "LocalAppData"
    monkeypatch.setenv("LOCALAPPDATA", str(local_app_data))

    assert sys_config.processed_dir == (local_app_data / "VueInvoiceManager" / "storage" / "processed").resolve()
    assert sys_config.processed_dir != sys_config.temp_uploads_dir

    custom_processed = tmp_path / "perm_processed"
    monkeypatch.setenv("PROCESSED_DIR", str(custom_processed))
    assert sys_config.processed_dir == custom_processed.resolve()


def test_runtime_paths_default_to_appdata_and_assets_stay_in_repo(monkeypatch, tmp_path):
    for key in ("SQLITE_DB_PATH", "OUTPUT_DIR", "RUN_LOG_DIR", "TEMPLATE_IMAGE_DIR"):
        monkeypatch.delenv(key, raising=False)

    local_app_data = tmp_path / "LocalAppData"
    monkeypatch.setenv("LOCALAPPDATA", str(local_app_data))
    base = (local_app_data / "VueInvoiceManager").resolve()

    assert sys_config.sqlite_db_path == base / "storage" / "db" / "invoice_registry.db"
    assert sys_config.output_dir == base / "storage" / "generated"
    assert sys_config.run_log_dir == base / "run_log"

    assert sys_config.master_config_path == (PROJECT_ROOT / "assets" / "master_config.json").resolve()
    assert sys_config.master_config_path.exists()
    assert sys_config.template_image_dir == (PROJECT_ROOT / "assets" / "images").resolve()
    assert (sys_config.template_image_dir / "stamp.png").exists()


def test_blueprint_and_invoice_upload_dirs_are_isolated(monkeypatch, tmp_path):
    monkeypatch.setenv("TEMP_UPLOADS_DIR", str(tmp_path / "temp_root"))

    bp_path = TempFileStorage.get_temp_path("template.xlsx", prefix="scan")
    assert bp_path.parent == sys_config.blueprint_uploads_dir
    assert bp_path.name == "scan_template.xlsx"

    mock_db = MagicMock()
    mock_db.query.return_value.filter.return_value.first.return_value = None
    inv_folder = get_source_folder(mock_db)
    assert inv_folder == sys_config.invoice_uploads_dir
    assert inv_folder.exists()
    assert inv_folder != bp_path.parent


def test_cleanup_expired_files_retention_and_validation(tmp_path):
    now = 1_800_000_000.0
    root = tmp_path / "cleanup_root"
    nested_old_dir = root / "nested" / "deep"
    nested_mixed_dir = root / "mixed"
    nested_old_dir.mkdir(parents=True)
    nested_mixed_dir.mkdir(parents=True)

    exact_day = root / "exact_24h.xlsx"
    older_file = nested_old_dir / "older.xlsx"
    fresh_file = nested_mixed_dir / "fresh.xlsx"
    stale_in_mixed = nested_mixed_dir / "stale.xlsx"

    for f in (exact_day, older_file, fresh_file, stale_in_mixed):
        f.write_bytes(b"data")

    _set_file_age(exact_day, now, 86400)
    _set_file_age(older_file, now, 90000)
    _set_file_age(stale_in_mixed, now, 86401)
    _set_file_age(fresh_file, now, 86399)

    deleted = TempFileStorage.cleanup_expired_files(root, max_age_seconds=86400, now=now)

    assert deleted == 3
    assert root.exists()
    assert not exact_day.exists()
    assert not older_file.exists()
    assert not stale_in_mixed.exists()
    assert not nested_old_dir.exists()
    assert not (root / "nested").exists()
    assert fresh_file.exists()

    with pytest.raises(ValueError, match="non-negative"):
        TempFileStorage.cleanup_expired_files(root, max_age_seconds=-1, now=now)


def test_cleanup_temp_uploads_preserves_processed_and_external_dirs(monkeypatch, tmp_path):
    now = 1_800_000_000.0
    monkeypatch.setenv("TEMP_UPLOADS_DIR", str(tmp_path / "temp_root"))
    monkeypatch.setenv("PROCESSED_DIR", str(tmp_path / "processed_perm"))

    inv_old = sys_config.invoice_uploads_dir / "old_invoice.xlsx"
    inv_fresh = sys_config.invoice_uploads_dir / "fresh_invoice.xlsx"
    bp_old = sys_config.blueprint_uploads_dir / "runtime_blueprints" / "CLW_KH" / "old_bp.xlsx"
    processed_old = sys_config.processed_dir / "permanent.json"
    external_dir = tmp_path / "user_source_folder"
    external_old = external_dir / "external.xlsx"

    for f in (inv_old, inv_fresh, bp_old, processed_old, external_old):
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_text("payload", encoding="utf-8")
        _set_file_age(f, now, 100000)
    _set_file_age(inv_fresh, now, 60)

    deleted = TempFileStorage.cleanup_temp_uploads(max_age_seconds=86400, now=now)

    assert deleted == 2
    assert not inv_old.exists()
    assert not bp_old.exists()
    assert inv_fresh.exists()
    assert processed_old.exists()
    assert external_old.exists()


def test_shipment_service_reads_from_processed_dir(monkeypatch, tmp_path):
    monkeypatch.setenv("PROCESSED_DIR", str(tmp_path / "perm_processed"))
    monkeypatch.setenv("RUN_LOG_DIR", str(tmp_path / "run_log"))
    sys_config.processed_dir.mkdir(parents=True, exist_ok=True)

    sample_payload = {"detail_tables": [[{"col_po": "PO-1"}]]}
    target_json = sys_config.processed_dir / "TEST123.json"
    target_json.write_text(json.dumps(sample_payload), encoding="utf-8")

    service = ShipmentService()
    history = service.get_history()
    assert len(history) == 1
    assert history[0]["filename"] == "TEST123.json"
    assert history[0]["type"] == "processed"
    assert history[0]["item_count"] == 1

    loaded = service.get_history_item("TEST123.json", source="processed")
    assert loaded == sample_payload
