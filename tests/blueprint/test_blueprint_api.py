import pytest
from pathlib import Path
from fastapi.testclient import TestClient
from sqlalchemy.orm import Session

from api.main import app
from core.database.db_manager import get_db
from core.services.blueprint_service import BlueprintService


@pytest.fixture
def mock_db(mocker):
    """Behavior spy fixture for database session (no SQLite engine)."""
    return mocker.MagicMock(spec=Session)


@pytest.fixture
def client(mock_db):
    """TestClient wired with mock_db dependency override."""
    app.dependency_overrides[get_db] = lambda: mock_db
    with TestClient(app) as test_client:
        yield test_client
    app.dependency_overrides.clear()


def test_blueprint_scan_and_generate_flow(client, mocker, canonical_template_path: Path, kh_template: dict):
    # 1. Behavior spy for template scanner
    mock_scan = mocker.patch.object(
        BlueprintService,
        "scan_and_analyze_template",
        return_value={
            "status": "needs_mapping",
            "file_token": "scan_test_template.xlsx",
            "unknown_headers": ["Random Unmapped Column"],
            "unconfirmed_footers": [],
            "unrecognized_sheets": ["DeepSheet"],
            "warnings": [],
            "preview_analysis": {}
        }
    )

    # 2. Upload vetted template fixture to Step 1: /api/blueprint/scan
    with open(canonical_template_path, "rb") as f:
        response = client.post(
            "/api/blueprint/scan",
            files={"file": (canonical_template_path.name, f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}
        )
    assert response.status_code == 200
    scan_data = response.json()
    assert scan_data["status"] == "needs_mapping"
    assert scan_data["file_token"] == "scan_test_template.xlsx"
    assert "Random Unmapped Column" in scan_data["unknown_headers"]
    mock_scan.assert_called_once()

    # 3. Behavior spy for blueprint generator
    mock_generate = mocker.patch.object(
        BlueprintService,
        "generate_blueprint",
        return_value={"status": "success", "message": "generated and saved to database"}
    )

    generate_payload = {
        "file_token": scan_data["file_token"],
        "customer_code": "APITESTGEN",
        "locale": "KH",
        "mappings": {
            "P.O. No.": "col_po",
            "Random Unmapped Column": "col_desc",
            "Quantity": "col_qty_sf",
            "Unit Price": "col_unit_price",
            "Amount": "col_amount"
        },
        "footer_mappings": [],
        "pricing_mode": "standard"
    }

    response = client.post("/api/blueprint/generate", json=generate_payload)
    assert response.status_code == 200
    gen_data = response.json()
    assert gen_data["status"] == "success"
    assert "generated and saved to database" in gen_data["message"]
    mock_generate.assert_called_once_with(
        file_token="scan_test_template.xlsx",
        customer_code="APITESTGEN",
        locale="KH",
        mappings=generate_payload["mappings"],
        footer_mappings=[],
        pricing_mode="standard"
    )

    # 4. Behavior spy for template view
    mock_view_bp = mocker.patch.object(
        BlueprintService,
        "view_blueprint",
        return_value=kh_template
    )
    response = client.get("/api/template/view?customer_code=APITESTGEN&locale=KH")
    assert response.status_code == 200
    template_data = response.json()
    assert "template_layout" in template_data
    assert "Invoice" in template_data["template_layout"]
    mock_view_bp.assert_called_once_with("APITESTGEN", "KH")


def test_unrecognized_sheets_detection(client, canonical_template_path: Path):
    # Upload vetted template fixture which naturally contains unrecognized sheet 'DeepSheet'
    with open(canonical_template_path, "rb") as f:
        response = client.post(
            "/api/template/analyze?ignore_missing_description=true",
            files={"file": (canonical_template_path.name, f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}
        )
    assert response.status_code == 200
    data = response.json()
    assert "unrecognized_sheets" in data
    assert "DeepSheet" in data["unrecognized_sheets"]


def test_analyze_existing_template(client, mocker, canonical_template_path: Path):
    mocker.patch(
        "api.routers.upload.get_source_folder",
        return_value=canonical_template_path.parent
    )

    # 1. Existing template analysis succeeds using vetted fixture
    response = client.post(
        "/api/template/analyze-existing",
        json={"filename": canonical_template_path.name, "ignore_missing_description": True}
    )
    assert response.status_code == 200
    data = response.json()
    assert "missing_headers" in data
    assert "missing_footers" in data
    assert "temp_filename" in data

    # 2. Non-existent file returns 404
    response_404 = client.post(
        "/api/template/analyze-existing",
        json={"filename": "non_existent_file.xlsx"}
    )
    assert response_404.status_code == 404
