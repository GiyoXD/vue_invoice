import copy
import io
from pathlib import Path

import openpyxl
import pytest

from core.database.repositories import BlueprintRepository
from core.invoice_generator.models.request import GenerationOptions
from core.orchestrator import Orchestrator
from core.services.adjustment_service import AdjustmentService

_EXCEL_ERRORS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A")


@pytest.fixture(scope="module")
def clw_blueprint_bundle():
    tpl_path = Path(__file__).resolve().parents[1] / "fixtures" / "templates" / "INV&PL CLW26041 DAF(2)(1).xlsx"
    return Orchestrator().generate_blueprint_bundle(
        template_path=tpl_path,
        custom_prefix="CLW",
        ignore_missing_description=True,
    )


def _assert_no_excel_errors(wb: openpyxl.Workbook) -> None:
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    for err in _EXCEL_ERRORS:
                        assert err not in val, f"Excel error {err} found in {sheet_name}: {val!r}"


def _run_with_bundle(tmp_path: Path, doc, bundle, **opt_kwargs):
    cfg, tpl_json, tpl_bytes = bundle
    opts = GenerationOptions(
        return_bytes=True,
        explicit_config_data=copy.deepcopy(cfg),
        explicit_template_json_data=copy.deepcopy(tpl_json),
        explicit_template_xlsx_bytes=tpl_bytes,
        **opt_kwargs,
    )
    return Orchestrator().generate_invoice(
        json_path=tmp_path / "CLW26038.json",
        output_path=tmp_path / "out.xlsx",
        template_dir=tmp_path,
        config_dir=tmp_path,
        input_data_dict=doc,
        options=opts,
    )


def test_generate_invoice_standard_e2e(tmp_path: Path, golden_invoice, clw_blueprint_bundle):
    fname, out_bytes = _run_with_bundle(tmp_path, golden_invoice, clw_blueprint_bundle)
    assert fname == "INV&PL CLW26038-1&2.xlsx"

    wb = openpyxl.load_workbook(io.BytesIO(out_bytes), data_only=False)
    assert wb.sheetnames == ["Invoice", "Packing list", "DeepSheet"]
    _assert_no_excel_errors(wb)

    inv_ws = wb["Invoice"]
    assert len(golden_invoice.aggregations.standard) == 9
    assert inv_ws["B19"].value == "PT2FL94"
    assert str(inv_ws["E19"].value) == "140528"
    assert inv_ws["F19"].value == pytest.approx(11961.5)
    assert inv_ws["G19"].value == pytest.approx(1.25)

    for r in range(19, 28):
        assert inv_ws[f"H{r}"].value == f"=ROUND(F{r} * G{r}, 2)"

    total_sqft = sum(float(inv_ws[f"F{r}"].value) for r in range(19, 28))
    assert total_sqft == pytest.approx(float(golden_invoice.footer_data.grand_total.col_qty_sf))

    assert inv_ws["B28"].value == "(HS.CODE: 4107.12.00)"
    assert inv_ws["B29"].value == "TOTAL OF:"
    assert inv_ws["C29"].value == "35 PALLETS"
    assert inv_ws["F29"].value == "=SUM(F19:F27)"
    assert inv_ws["H29"].value == "=SUM(H19:H27)"

    pl_ws = wb["Packing list"]
    for col in ("F", "G", "H", "I", "J"):
        assert pl_ws[f"{col}35"].value == f"=SUM({col}20:{col}33)"
        assert pl_ws[f"{col}66"].value == f"=SUM({col}39:{col}64)"

    assert pl_ws["C67"].value == "BUFFALO LEATHER"
    assert pl_ws["E67"].value == "32 PALLETS"
    assert pl_ws["G67"].value == pytest.approx(310310.7)
    assert pl_ws["C68"].value == "COW LEATHER"
    assert pl_ws["E68"].value == "3 PALLETS"
    assert pl_ws["G68"].value == pytest.approx(20596.7)


def test_generate_invoice_daf_e2e(tmp_path: Path, golden_invoice, clw_blueprint_bundle):
    fname, out_bytes = _run_with_bundle(tmp_path, golden_invoice, clw_blueprint_bundle, daf_mode=True)
    assert fname == "INV&PL CLW26038-1&2 DAF.xlsx"

    wb = openpyxl.load_workbook(io.BytesIO(out_bytes), data_only=False)
    assert wb.sheetnames == ["Invoice", "Packing list", "DeepSheet"]
    _assert_no_excel_errors(wb)

    inv_ws = wb["Invoice"]
    assert len(golden_invoice.aggregations.daf) == 2
    assert inv_ws["F19"].value == pytest.approx(310310.7)
    assert inv_ws["G19"].value == "=ROUND(H19 / F19, 7)"
    assert inv_ws["H19"].value == pytest.approx(267796.2)

    assert inv_ws["F20"].value == pytest.approx(20596.7)
    assert inv_ws["G20"].value == "=ROUND(H20 / F20, 7)"
    assert inv_ws["H20"].value == pytest.approx(25745.88)

    assert inv_ws["B23"].value == "TOTAL OF:"
    assert inv_ws["C23"].value == "35 PALLETS"
    assert inv_ws["F23"].value == "=SUM(F19:F21)"
    assert inv_ws["H23"].value == "=SUM(H19:H21)"


def test_generate_invoice_price_adjustment_propagates_to_workbook(tmp_path: Path, golden_invoice, clw_blueprint_bundle):
    adjusted = golden_invoice.model_copy(deep=True)
    AdjustmentService.apply_price_adjustments(adjusted, [["Discount", -5000.0]])

    _, daf_bytes = _run_with_bundle(tmp_path / "daf", adjusted, clw_blueprint_bundle, daf_mode=True)
    daf_wb = openpyxl.load_workbook(io.BytesIO(daf_bytes), data_only=False)
    _assert_no_excel_errors(daf_wb)
    daf_ws = daf_wb["Invoice"]
    expected_total = float(golden_invoice.footer_data.grand_total.col_amount) - 5000.0
    assert daf_ws["H19"].value + daf_ws["H20"].value == pytest.approx(expected_total, abs=0.01)
    assert daf_ws["G19"].value == "=ROUND(H19 / F19, 7)"
    assert daf_ws["H23"].value == "=SUM(H19:H21)"

    _, std_bytes = _run_with_bundle(tmp_path / "std", adjusted, clw_blueprint_bundle, daf_mode=False)
    std_wb = openpyxl.load_workbook(io.BytesIO(std_bytes), data_only=False)
    _assert_no_excel_errors(std_wb)
    std_ws = std_wb["Invoice"]
    for r in range(19, 28):
        assert std_ws[f"H{r}"].value == f"=ROUND(F{r} * G{r}, 2)"
    assert std_ws["G19"].value == pytest.approx(1.23)
    assert std_ws["G21"].value == pytest.approx(0.85)
    assert std_ws["H29"].value == "=SUM(H19:H27)"


def test_generate_invoice_resolves_blueprint_from_db(db, tmp_path: Path, golden_invoice, clw_blueprint_bundle):
    cfg, tpl_json, tpl_bytes = clw_blueprint_bundle
    BlueprintRepository(db).save_blueprint(
        customer_code="CLW",
        locale="KH",
        config_data=copy.deepcopy(cfg),
        template_json_data=copy.deepcopy(tpl_json),
        xlsx_bytes=tpl_bytes,
        filename="CLW_KH.xlsx",
    )

    fname, out_bytes = Orchestrator().generate_invoice(
        json_path=tmp_path / "CLW26038.json",
        output_path=tmp_path / "out.xlsx",
        template_dir=tmp_path,
        config_dir=tmp_path,
        input_data_dict=golden_invoice,
        options=GenerationOptions(return_bytes=True),
    )
    assert fname == "INV&PL CLW26038-1&2.xlsx"

    wb = openpyxl.load_workbook(io.BytesIO(out_bytes), data_only=False)
    assert wb.sheetnames == ["Invoice", "Packing list", "DeepSheet"]
    _assert_no_excel_errors(wb)
    assert wb["Invoice"]["H29"].value == "=SUM(H19:H27)"
