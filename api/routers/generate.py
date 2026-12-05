import logging
from decimal import Decimal
from typing import Any, List, Optional

from fastapi import APIRouter
from fastapi.responses import JSONResponse
from pydantic import BaseModel

from core.orchestrator import Orchestrator
from core.services.generation_service import (
    CorruptJsonDataError,
    GenerationBatchError,
    GenerationCommand,
    GenerationService,
    GenerationTarget,
    InvalidGenerationInputError,
    NoFilesGeneratedError,
    ProcessedJsonNotFoundError,
)

router = APIRouter(prefix="/api", tags=["generate"])
logger = logging.getLogger(__name__)
orchestrator = Orchestrator()


class TargetItem(BaseModel):
    loc: str
    mode: str


class GenerateRequest(BaseModel):
    identifier: str
    json_path: str
    invoice_no: str
    invoice_date: str
    invoice_ref: Optional[str] = ""
    generate_standard: bool = True
    generate_custom: bool = False
    generate_daf: bool = False
    generate_kh: bool = False
    generate_vn: bool = False
    generate_item_merged: bool = False
    targets: Optional[List[TargetItem]] = None
    price_adjustment: Optional[List[List[Any]]] = None
    global_unit_price: Optional[Decimal] = None  # For 'net' pricing mode (shipping lists)
    pricing_net_weight: bool = False
    auto_fit: bool = True
    split_sheets: bool = False


def _to_generation_command(request: GenerateRequest) -> GenerationCommand:
    targets = (
        tuple(GenerationTarget(loc=t.loc, mode=t.mode) for t in request.targets)
        if request.targets is not None
        else None
    )
    return GenerationCommand(
        identifier=request.identifier,
        json_path=request.json_path,
        invoice_no=request.invoice_no,
        invoice_date=request.invoice_date,
        invoice_ref=request.invoice_ref or "",
        generate_standard=request.generate_standard,
        generate_custom=request.generate_custom,
        generate_daf=request.generate_daf,
        generate_kh=request.generate_kh,
        generate_vn=request.generate_vn,
        generate_item_merged=request.generate_item_merged,
        targets=targets,
        price_adjustment=request.price_adjustment,
        global_unit_price=request.global_unit_price,
        pricing_net_weight=request.pricing_net_weight,
        auto_fit=request.auto_fit,
        split_sheets=request.split_sheets,
    )


@router.post("/generate")
def generate_invoice(request: GenerateRequest):
    """
    Trigger invoice generation with metadata overrides.
    Supports generating multiple variations (Standard, Custom, DAF).
    """
    try:
        result = GenerationService(orchestrator=orchestrator).generate(
            _to_generation_command(request)
        )
        return {
            "status": "completed",
            "output_paths": result.output_paths,
            "message": f"Generated {len(result.output_paths)} invoices.",
            "files": result.files,
            "errors": result.errors if result.errors else None,
            "metadata": result.metadata,
            "metadata_error": None,
        }
    except InvalidGenerationInputError as exc:
        return JSONResponse(status_code=400, content={"error": str(exc)})
    except ProcessedJsonNotFoundError as exc:
        return JSONResponse(status_code=404, content={"error": str(exc)})
    except CorruptJsonDataError as exc:
        return JSONResponse(
            status_code=422,
            content={
                "error": str(exc),
                "step": "Load Parsed Data",
                "details": [f"File: {exc.filename}", f"Parse error: {exc.parse_error}"],
            },
        )
    except NoFilesGeneratedError as exc:
        return JSONResponse(status_code=400, content={"error": str(exc), "details": []})
    except GenerationBatchError as exc:
        status_code = 422 if exc.is_config_error else 500
        return JSONResponse(
            status_code=status_code,
            content={"error": exc.error_message, "details": exc.details},
        )
    except Exception as exc:
        logger.error("Invoice generation failed", exc_info=True)
        return JSONResponse(
            status_code=500,
            content={
                "error": f"Internal server error during invoice generation: {exc}",
                "details": [str(exc)],
                "step": "Invoice Generation",
            },
        )
