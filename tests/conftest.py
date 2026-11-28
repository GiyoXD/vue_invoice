import json
from pathlib import Path
import shutil
import pytest

from core.models.invoice_document import InvoiceDocument
from core.invoice_generator.models.config import ClientConfigBundle

FIXTURES_DIR = Path(__file__).parent / "fixtures"
INVOICES_DIR = FIXTURES_DIR / "invoices"
BLUEPRINTS_DIR = FIXTURES_DIR / "blueprints"
SHIPPING_LISTS_DIR = FIXTURES_DIR / "shipping_lists"
TEMPLATES_DIR = FIXTURES_DIR / "templates"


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
