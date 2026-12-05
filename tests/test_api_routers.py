import json
from pathlib import Path
import pytest
from sqlalchemy.orm import Session

from core.database.db_manager import Blueprint, BlueprintTemplate
from core.database.models.system import SystemSetting


@pytest.fixture
def mock_db(mocker):
    return mocker.MagicMock(spec=Session)


@pytest.fixture
def client(mock_db):
    from api.main import app
    from core.database.db_manager import get_db
    from fastapi.testclient import TestClient

    app.dependency_overrides[get_db] = lambda: mock_db
    with TestClient(app) as test_client:
        yield test_client
    app.dependency_overrides.clear()


def test_api_template_flow(client, mock_db, mocker, kh_config_bundle, kh_template, canonical_template_path):
    from core.database.repositories import BlueprintRepository

    active_blueprints = {}

    def mock_get_blueprint(customer_code: str, locale: str = "KH"):
        return active_blueprints.get(f"{customer_code}_{locale}")

    def mock_get_all_blueprints():
        return list(active_blueprints.values())

    def mock_delete_blueprint(customer_code: str, locale: str = "KH"):
        key = f"{customer_code}_{locale}"
        if key in active_blueprints:
            bp = active_blueprints.pop(key)
            mock_db.delete(bp)
            mock_db.commit()
            return True
        return False

    mocker.patch.object(BlueprintRepository, "get_blueprint", side_effect=mock_get_blueprint)
    mocker.patch.object(BlueprintRepository, "get_all_blueprints", side_effect=mock_get_all_blueprints)
    mocker.patch.object(BlueprintRepository, "delete_blueprint", side_effect=mock_delete_blueprint)

    # 1. View non-existent template
    response = client.get("/api/template/view?customer_code=APITEST&locale=KH")
    assert response.status_code == 404

    # 2. Populate blueprint model in-memory from vetted fixtures (zero database insert)
    blueprint = Blueprint(
        customer_code="APITEST",
        locale="KH",
        description="API Test Blueprint",
        config_json=kh_config_bundle.model_dump(by_alias=True),
        template_json=kh_template,
    )
    blueprint.template_binary = BlueprintTemplate(
        filename="APITEST_KH.xlsx",
        xlsx_blob=canonical_template_path.read_bytes(),
    )
    active_blueprints["APITEST_KH"] = blueprint

    # 3. List templates and verify customer_code and locale
    response = client.get("/api/templates")
    assert response.status_code == 200
    templates_list = response.json()
    api_test_tmpl = next((t for t in templates_list if t["name"] == "APITEST_KH"), None)
    assert api_test_tmpl is not None
    assert api_test_tmpl["customer_code"] == "APITEST"
    assert api_test_tmpl["locale"] == "KH"

    # 4. View template details using real cell from kh_template
    response = client.get("/api/template/view?customer_code=APITEST&locale=KH")
    assert response.status_code == 200
    data = response.json()
    sheet = data["template_layout"]["Invoice"]
    row0 = next(r for r in sheet["header_rows"] if r["relative_index"] == 0)
    cell_a1 = next(c for c in row0["cells"] if c["col_index"] == 1)
    assert cell_a1["value"] == "CALIFOR UPHOLSTERY MATERIALS CO., LTD."

    # 5. Patch template cell overrides
    response = client.patch(
        "/api/template/cell",
        json={
            "customer_code": "APITEST",
            "locale": "KH",
            "sheet_name": "Invoice",
            "cell_address": "A1",
            "overrides": {"standard": "New Overridden Value"},
        },
    )
    assert response.status_code == 200
    mock_db.commit.assert_called()

    # 6. Verify cell patch reflected in model
    response = client.get("/api/template/view?customer_code=APITEST&locale=KH")
    assert response.status_code == 200
    data = response.json()
    sheet = data["template_layout"]["Invoice"]
    row0 = next(r for r in sheet["header_rows"] if r["relative_index"] == 0)
    cell_a1 = next(c for c in row0["cells"] if c["col_index"] == 1)
    cell_val = cell_a1["value"]
    assert isinstance(cell_val, dict)
    assert cell_val["standard"] == "New Overridden Value"

    # 7. Patch template notes
    response = client.patch(
        "/api/template/notes",
        json={
            "customer_code": "APITEST",
            "locale": "KH",
            "notes": "Test Client Notes",
        },
    )
    assert response.status_code == 200
    mock_db.commit.assert_called()

    # 8. Verify notes were saved
    response = client.get("/api/template/view?customer_code=APITEST&locale=KH")
    assert response.status_code == 200
    data = response.json()
    assert data["notes"] == "Test Client Notes"

    # 9. Delete template
    response = client.delete("/api/template/APITEST?locale=KH")
    assert response.status_code == 200
    mock_db.delete.assert_called_once_with(blueprint)

    # 10. Verify template deleted
    response = client.get("/api/template/view?customer_code=APITEST&locale=KH")
    assert response.status_code == 404


def test_api_source_folder(client, mock_db, tmp_path, mocker):
    settings_store = {}

    def mock_query(model):
        query_mock = mocker.MagicMock()

        def mock_filter(*args, **kwargs):
            filter_mock = mocker.MagicMock()

            def mock_first():
                if "source_files_folder" in settings_store:
                    return SystemSetting(
                        key="source_files_folder",
                        value_json=json.dumps(settings_store["source_files_folder"]),
                    )
                return None

            filter_mock.first = mock_first
            return filter_mock

        query_mock.filter = mock_filter
        return query_mock

    def mock_add(obj):
        if isinstance(obj, SystemSetting):
            settings_store[obj.key] = json.loads(obj.value_json)

    mock_db.query.side_effect = mock_query
    mock_db.add.side_effect = mock_add

    # 1. Test GET default source folder
    response = client.get("/api/source-folder")
    assert response.status_code == 200
    data = response.json()
    assert "folder_path" in data

    # 2. Test POST empty / whitespace folder
    res_empty = client.post("/api/source-folder", json={"folder_path": ""})
    assert res_empty.status_code == 400
    assert "Folder path cannot be empty" in res_empty.json()["error"]

    res_ws = client.post("/api/source-folder", json={"folder_path": "   "})
    assert res_ws.status_code == 400
    assert "Folder path cannot be empty" in res_ws.json()["error"]

    # 3. Test POST invalid non-existent folder
    invalid_path = str(tmp_path / "non_existent_dir_12345")
    response = client.post("/api/source-folder", json={"folder_path": invalid_path})
    assert response.status_code == 400

    # 4. Test POST valid folder
    valid_folder = tmp_path / "custom_sources"
    valid_folder.mkdir(parents=True, exist_ok=True)
    response = client.post("/api/source-folder", json={"folder_path": str(valid_folder)})
    assert response.status_code == 200
    data = response.json()
    assert data["status"] == "success"
    assert data["folder_path"] == str(valid_folder.resolve())
    mock_db.commit.assert_called()

    # 5. Test GET updated folder
    response = client.get("/api/source-folder")
    assert response.status_code == 200
    assert response.json()["folder_path"] == str(valid_folder.resolve())


def test_api_source_files(client, mock_db, tmp_path, mocker, sample_shipping_list_path):
    import shutil

    source_dir = tmp_path / "source_files_dir"
    source_dir.mkdir(parents=True, exist_ok=True)
    mocker.patch("api.routers.upload.get_source_folder", return_value=source_dir)

    # Create files using real vetted fixture
    f1 = source_dir / "sample_a.xlsx"
    shutil.copy2(sample_shipping_list_path, f1)
    f2 = source_dir / "sample_b.xls"
    shutil.copy2(sample_shipping_list_path, f2)
    f_temp = source_dir / "~$sample_temp.xlsx"
    f_temp.write_bytes(b"temp excel")
    f_txt = source_dir / "ignore.txt"
    f_txt.write_text("ignore me")

    # Call GET /api/source-files
    response = client.get("/api/source-files")
    assert response.status_code == 200
    data = response.json()
    assert "files" in data
    assert "folder_path" in data
    filenames = [f["filename"] for f in data["files"]]
    assert "sample_a.xlsx" in filenames
    assert "sample_b.xls" in filenames
    assert "~$sample_temp.xlsx" not in filenames
    assert "ignore.txt" not in filenames
    assert len(data["files"]) == 2


def test_api_security_path_traversal_and_extensions(client, mock_db, tmp_path, mocker):
    source_dir = tmp_path / "sec_source_dir"
    source_dir.mkdir(parents=True, exist_ok=True)
    mocker.patch("api.routers.upload.get_source_folder", return_value=source_dir)

    # 1. Reject invalid extensions for /api/process-existing
    res = client.post("/api/process-existing", json={"filename": "test.exe"})
    assert res.status_code == 400
    assert "Only .xlsx and .xls files are supported" in res.json()["error"]

    res = client.post("/api/process-existing", json={"filename": "../../malicious.exe"})
    assert res.status_code == 400
    assert "Only .xlsx and .xls files are supported" in res.json()["error"]

    # 2. Path traversal sanitized for /api/process-existing (missing file returns 404)
    res = client.post("/api/process-existing", json={"filename": "../../malicious.xlsx"})
    assert res.status_code == 404
    assert res.json()["error"] == "File not found: malicious.xlsx"

    # 3. Reject invalid extensions for /api/open-file
    res = client.post("/api/open-file", json={"filename": "test.exe"})
    assert res.status_code == 400
    assert "Only .xlsx and .xls files are supported" in res.json()["error"]

    res = client.post("/api/open-file", json={"filename": "../../malicious.exe"})
    assert res.status_code == 400
    assert "Only .xlsx and .xls files are supported" in res.json()["error"]

    # 4. Path traversal sanitized for /api/open-file
    res = client.post("/api/open-file", json={"filename": "../../malicious.xlsx"})
    assert res.status_code == 404
    assert res.json()["error"] == "File not found: malicious.xlsx"

    # 5. Reject invalid extensions for /api/upload
    res = client.post(
        "/api/upload",
        files={"file": ("malicious.exe", b"MZbinarycontent", "application/octet-stream")},
    )
    assert res.status_code == 400
    assert "Only .xlsx and .xls files are supported" in res.json()["error"]

    res = client.post(
        "/api/upload",
        files={"file": ("script.sh", b"#!/bin/bash\necho hello", "text/plain")},
    )
    assert res.status_code == 400
    assert "Only .xlsx and .xls files are supported" in res.json()["error"]


def test_api_process_existing_and_open(client, mock_db, tmp_path, mocker, sample_shipping_list_path):
    import shutil

    source_dir = tmp_path / "source_proc_dir"
    source_dir.mkdir(parents=True, exist_ok=True)
    mocker.patch("api.routers.upload.get_source_folder", return_value=source_dir)

    target_name = sample_shipping_list_path.name
    shutil.copy2(sample_shipping_list_path, source_dir / target_name)

    # 1. Test process non-existent file
    response = client.post("/api/process-existing", json={"filename": "missing.xlsx"})
    assert response.status_code == 404

    # 2. Test process existing file
    response = client.post("/api/process-existing", json={"filename": target_name})
    assert response.status_code in [200, 422]
    if response.status_code == 200:
        data = response.json()
        assert data["status"] == "success"
        assert data["file_name"] == target_name
        assert "identifier" in data
        assert "json_path" in data

    # 3. Test open-file (spy on launch methods)
    mock_startfile = mocker.patch("os.startfile", create=True)
    mock_popen = mocker.patch("subprocess.Popen")

    # 4. Open non-existent file
    response = client.post("/api/open-file", json={"filename": "missing.xlsx"})
    assert response.status_code == 404

    # 5. Open existing file
    response = client.post("/api/open-file", json={"filename": target_name})
    assert response.status_code == 200
    assert response.json()["status"] == "success"
    assert mock_startfile.call_count == 1 or mock_popen.call_count == 1


def test_api_generate_repeated_price_adjustment_does_not_stack(
    client, tmp_path, mocker, golden_invoice, sample_shipping_list_path
):
    from core.invoice_generator.loaders import BlueprintLoader
    from core.system_config import sys_config
    import api.routers.generate as generate_router

    mocker.patch.object(
        type(sys_config),
        "processed_dir",
        new_callable=mocker.PropertyMock,
        return_value=tmp_path,
    )

    # 1. Write golden_invoice to tmp_path / "test_adj.json"
    test_adj_path = tmp_path / "test_adj.json"
    test_adj_path.write_text(golden_invoice.model_dump_json(by_alias=True, indent=4), encoding="utf-8")

    # 2. Mock BlueprintLoader method behavior
    mocker.patch.object(BlueprintLoader, "load_all_variants", return_value=[])

    # 3. Mock orchestrator method behavior and spy on calls
    mock_generate = mocker.patch.object(
        generate_router.orchestrator,
        "generate_invoice",
        return_value=[("test.xlsx", sample_shipping_list_path.read_bytes())],
    )

    base_amount = float(golden_invoice.footer_data.grand_total.col_amount)

    # 4. Call client.post("/api/generate") with price_adjustment=[["Discount", -20.0]]
    payload = {
        "identifier": "test_adj",
        "json_path": str(test_adj_path),
        "invoice_no": "INV-001",
        "invoice_date": "2026-09-03",
        "price_adjustment": [["Discount", -20.0]],
    }
    res1 = client.post("/api/generate", json=payload)
    assert res1.status_code == 200

    with open(test_adj_path, "r", encoding="utf-8") as f:
        persisted1 = json.load(f)
    assert float(persisted1["footer_data"]["grand_total"]["col_amount"]) == round(base_amount - 20.0, 2)
    assert persisted1.get("price_adjustment") == [["Discount", -20.0]]

    # 5. Call client.post("/api/generate") AGAIN with the same price_adjustment=[["Discount", -20.0]]
    res2 = client.post("/api/generate", json=payload)
    assert res2.status_code == 200

    with open(test_adj_path, "r", encoding="utf-8") as f:
        persisted2 = json.load(f)
    assert float(persisted2["footer_data"]["grand_total"]["col_amount"]) == round(base_amount - 20.0, 2)
    assert persisted2.get("price_adjustment") == [["Discount", -20.0]]

    # 6. Call client.post("/api/generate") with price_adjustment=None (clearing discount)
    payload_clear = {
        "identifier": "test_adj",
        "json_path": str(test_adj_path),
        "invoice_no": "INV-001",
        "invoice_date": "2026-09-03",
        "price_adjustment": None,
    }
    res3 = client.post("/api/generate", json=payload_clear)
    assert res3.status_code == 200

    with open(test_adj_path, "r", encoding="utf-8") as f:
        persisted3 = json.load(f)
    assert float(persisted3["footer_data"]["grand_total"]["col_amount"]) == base_amount
    assert persisted3.get("price_adjustment") == []

    assert mock_generate.call_count == 3


def test_api_generate_with_structured_targets(
    client, tmp_path, mocker, golden_invoice, sample_shipping_list_path
):
    from core.invoice_generator.loaders import BlueprintLoader
    from core.system_config import sys_config
    import api.routers.generate as generate_router

    mocker.patch.object(
        type(sys_config),
        "processed_dir",
        new_callable=mocker.PropertyMock,
        return_value=tmp_path,
    )

    test_json_path = tmp_path / "test_structured.json"
    test_json_path.write_text(golden_invoice.model_dump_json(by_alias=True, indent=4), encoding="utf-8")

    mocker.patch.object(BlueprintLoader, "load_all_variants", return_value=[])

    mock_generate = mocker.patch.object(
        generate_router.orchestrator,
        "generate_invoice",
        return_value=[("test.xlsx", sample_shipping_list_path.read_bytes())],
    )

    payload = {
        "identifier": "test_structured",
        "json_path": str(test_json_path),
        "invoice_no": "INV-001",
        "invoice_date": "2026-09-03",
        "targets": [{"loc": "Default", "mode": "Standard"}],
    }
    res = client.post("/api/generate", json=payload)
    assert res.status_code == 200
    mock_generate.assert_called_once()


def test_api_generate_path_safety_and_validation(
    client, tmp_path, mocker, golden_invoice
):
    from core.system_config import sys_config

    processed_dir = tmp_path / "processed"
    processed_dir.mkdir(parents=True, exist_ok=True)
    outside_dir = tmp_path / "outside"
    outside_dir.mkdir(parents=True, exist_ok=True)

    mocker.patch.object(
        type(sys_config),
        "processed_dir",
        new_callable=mocker.PropertyMock,
        return_value=processed_dir,
    )

    outside_json = outside_dir / "secret.json"
    original_outside_content = golden_invoice.model_dump_json(by_alias=True, indent=4)
    outside_json.write_text(original_outside_content, encoding="utf-8")

    base_payload = {
        "identifier": "test_doc",
        "invoice_no": "INV-001",
        "invoice_date": "2026-09-03",
    }

    # 1. Absolute path outside processed_dir -> 400 and untouched
    res_outside = client.post("/api/generate", json={**base_payload, "json_path": str(outside_json)})
    assert res_outside.status_code == 400
    assert outside_json.read_text(encoding="utf-8") == original_outside_content

    # 2. Traversal escaping processed_dir -> 400 and untouched
    traversal_path = f"{processed_dir}/../outside/secret.json"
    res_traversal = client.post("/api/generate", json={**base_payload, "json_path": traversal_path})
    assert res_traversal.status_code == 400
    assert outside_json.read_text(encoding="utf-8") == original_outside_content

    # 3. Non-.json file inside processed_dir -> 400
    txt_file = processed_dir / "not_json.txt"
    txt_file.write_text("hello", encoding="utf-8")
    res_ext = client.post("/api/generate", json={**base_payload, "json_path": str(txt_file)})
    assert res_ext.status_code == 400

    # 4. Missing .json file inside processed_dir -> 404
    res_missing = client.post(
        "/api/generate",
        json={**base_payload, "json_path": str(processed_dir / "missing.json")},
    )
    assert res_missing.status_code == 404

    # 5. Malicious identifier -> 400
    valid_json = processed_dir / "valid.json"
    valid_json.write_text(original_outside_content, encoding="utf-8")
    for bad_identifier in ("../evil", "sub/name", "sub\\name"):
        res_bad_id = client.post(
            "/api/generate",
            json={
                "identifier": bad_identifier,
                "json_path": str(valid_json),
                "invoice_no": "INV-001",
                "invoice_date": "2026-09-03",
            },
        )
        assert res_bad_id.status_code == 400

    # 6. Corrupt JSON inside processed_dir -> 422 Load Parsed Data
    corrupt_json = processed_dir / "corrupt.json"
    corrupt_json.write_text("{truncated", encoding="utf-8")
    res_corrupt = client.post(
        "/api/generate",
        json={**base_payload, "json_path": str(corrupt_json)},
    )
    assert res_corrupt.status_code == 422
    assert res_corrupt.json()["step"] == "Load Parsed Data"


@pytest.mark.parametrize("endpoint", ["/api/upload", "/api/process-existing"])
@pytest.mark.parametrize(
    ("error_factory", "expected_errors", "expected_bypassable"),
    [
        pytest.param(
            lambda DataValidationError: DataValidationError.combine(
                [
                    DataValidationError("Row 2: Tare mismatch", bypassable_kinds=("tare",)),
                    DataValidationError("CBM Errors:\nRow 3: Zero CBM", bypassable_kinds=("cbm",)),
                ]
            ),
            ["Row 2: Tare mismatch", "CBM Errors:\nRow 3: Zero CBM"],
            ["cbm", "tare"],
            id="combined_bypassable",
        ),
        pytest.param(
            lambda DataValidationError: DataValidationError("Row 1: Gross <= Net"),
            ["Row 1: Gross <= Net"],
            [],
            id="non_bypassable",
        ),
    ],
)
def test_api_upload_and_process_existing_422_contract(
    client, tmp_path, mocker, endpoint, error_factory, expected_errors, expected_bypassable
):
    import api.routers.upload as upload_router
    from core.data_parser.data_processor import DataValidationError

    source_dir = tmp_path / "source"
    source_dir.mkdir(parents=True, exist_ok=True)
    mocker.patch("api.routers.upload.get_source_folder", return_value=source_dir)
    mocker.patch.object(
        type(upload_router.sys_config),
        "processed_dir",
        new_callable=mocker.PropertyMock,
        return_value=tmp_path / "processed",
    )

    err = error_factory(DataValidationError)
    mocker.patch.object(
        upload_router.orchestrator,
        "process_excel_to_json",
        side_effect=err,
    )

    dummy_xlsx = b"PK\x03\x04"
    if endpoint == "/api/process-existing":
        (source_dir / "sample.xlsx").write_bytes(dummy_xlsx)
        response = client.post(endpoint, json={"filename": "sample.xlsx"})
    else:
        response = client.post(
            endpoint,
            files={
                "file": (
                    "sample.xlsx",
                    dummy_xlsx,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            },
        )

    assert response.status_code == 422
    assert response.json() == {
        "error": str(err),
        "errors": expected_errors,
        "bypassable": expected_bypassable,
        "step": "Data Validation",
    }


def test_frontend_static_cache_control(client):
    resp = client.get("/frontend/js/components/generator/FileUploader.js")
    assert resp.status_code == 200
    assert resp.headers.get("cache-control") == "no-cache"
    etag = resp.headers.get("etag")
    assert etag

    resp_304 = client.get(
        "/frontend/js/components/generator/FileUploader.js",
        headers={"If-None-Match": etag},
    )
    assert resp_304.status_code == 304
    assert resp_304.headers.get("cache-control") == "no-cache"

    health = client.get("/api/health")
    assert health.status_code == 200
    assert health.headers.get("cache-control") is None
