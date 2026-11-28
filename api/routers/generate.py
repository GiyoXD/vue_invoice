import logging
import json
import os
import tempfile
from decimal import Decimal
from fastapi import APIRouter
from fastapi.responses import JSONResponse
from pydantic import BaseModel
from typing import List, Optional, Any, Union, Dict
from pathlib import Path
from core.system_config import sys_config
from core.orchestrator import Orchestrator
from core.invoice_generator.resolvers import InvoiceAssetResolver
from core.services import AdjustmentService
from core.data_parser.data_processor import (
    build_aggregations,
    calculate_all_footers,
)
from core.models import Aggregations, InvoiceDocument, InvoiceInfo
from core.data_parser.util.serializer import Serializer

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

@router.post("/generate")
def generate_invoice(request: GenerateRequest):
    """
    Trigger invoice generation with metadata overrides.
    Supports generating multiple variations (Standard, Custom, DAF).
    """
    try:
        # Resolve paths
        json_path_obj = Path(request.json_path)
        if not json_path_obj.exists():
             return JSONResponse(status_code=404, content={"error": "JSON file not found. Please upload again."})

        # Define base output path (used temporarily by orchestrator for filename generation)
        # Will be created inside the loop context securely
        # Default Template/Config dirs
        template_dir = sys_config.bundled_dir
        config_dir = sys_config.bundled_dir

        # Load the existing JSON data
        try:
            with open(json_path_obj, 'r', encoding='utf-8') as f:
                full_data = json.load(f)
        except json.JSONDecodeError as jde:
             return JSONResponse(status_code=422, content={
                 "error": f"The processed data file is corrupt or incomplete (truncated JSON). Please re-upload the source Excel file.",
                 "step": "Load Parsed Data",
                 "details": [f"File: {json_path_obj.name}", f"Parse error: {str(jde)}"]
             })
        except Exception as e:
             return JSONResponse(status_code=500, content={"error": f"Failed to load JSON data: {str(e)}"})

        # Wrap loaded JSON
        doc = InvoiceDocument.model_validate(full_data)

        # Update with overrides
        doc.invoice_info = InvoiceInfo(
            col_inv_no=request.invoice_no,
            col_inv_date=request.invoice_date,
            col_inv_ref=request.invoice_ref or "",
        )

        # Price adjustments
        price_adj = request.price_adjustment

        # Net Weight Pricing Mode: inject computed columns if global_unit_price is provided
        if request.pricing_net_weight or request.global_unit_price is not None:
            doc.metadata.pricing_net_weight = True
            if request.global_unit_price is not None:
                AdjustmentService.apply_net_weight_pricing(doc, request.global_unit_price)

        # Always rebuild fresh aggregations and footers from detail_rows to prevent adjustment stacking
        pricing_column = "col_net" if doc.metadata.pricing_net_weight else "col_qty_sf"
        doc.aggregations = Aggregations.model_validate(build_aggregations(
            data=doc.detail_rows,
            decimals_map=doc.customer_decimals,
            chunk_size=doc.metadata.DAF_chunk_size,
            item_separator=doc.metadata.DAF_intra_separator,
            line_separator=doc.metadata.DAF_inter_separator,
            pricing_column=pricing_column,
        ))
        doc.footer_data = calculate_all_footers(
            processed_tables=doc.detail_tables,
            decimals_map=doc.customer_decimals,
            pricing_column=pricing_column,
        )
        doc.price_adjustment = []

        if price_adj:
            AdjustmentService.apply_price_adjustments(doc, price_adj)

        # Serialize once for disk persistence
        full_data = doc.model_dump(by_alias=True, exclude_none=True)

        # PERSIST changes to disk
        try:
            # Atomic write to prevent truncation
            temp_fd, temp_path = tempfile.mkstemp(
                suffix='.json.tmp', dir=str(json_path_obj.parent)
            )
            try:
                json_string = Serializer.serialize_to_json(full_data, indent=4)
                with os.fdopen(temp_fd, 'w', encoding='utf-8') as f:
                    f.write(json_string)
                    f.flush()
                    os.fsync(f.fileno())
                
                os.replace(temp_path, str(json_path_obj))
            except Exception:
                if os.path.exists(temp_path):
                    os.unlink(temp_path)
                raise
        except Exception as e:
            logger.warning(f"Failed to persist updated JSON to {json_path_obj}: {e}")
        
        results = []
        errors = []
        generated_files = []
        processed_any = False

        loop_tasks = []

        if request.targets is not None:
            # Resolve custom list of (variant, task)
            resolver = InvoiceAssetResolver(
                base_config_dir=sys_config.registry_dir,
                base_template_dir=sys_config.templates_dir
            )
            all_variants = resolver.resolve_all_variants(str(json_path_obj))
            variant_map = {v["suffix"]: v for v in all_variants}

            modes_map = {
                "Standard": {"suffix": "", "daf_mode": False, "custom_mode": False, "item_merged_mode": False, "name": "Standard Invoice"},
                "Custom": {"suffix": "_Custom", "daf_mode": False, "custom_mode": True, "item_merged_mode": False, "name": "Custom Invoice"},
                "DAF": {"suffix": "_DAF", "daf_mode": True, "custom_mode": False, "item_merged_mode": False, "name": "DAF Invoice"},
                "Item_Merged": {"suffix": "_ItemMerged", "daf_mode": False, "custom_mode": False, "item_merged_mode": True, "name": "Item-Merged Invoice"}
            }

            for t in request.targets:
                loc, mode = t.loc, t.mode

                if not loc or not mode or mode not in modes_map:
                    continue

                variant_suffix = f"_{loc}" if loc != "Default" else ""
                variant = variant_map.get(variant_suffix)
                if not variant and loc == "Default":
                    variant = {"suffix": "", "config_path": None, "template_path": None}
                elif not variant:
                    continue

                task = modes_map.get(mode)
                if not task:
                    continue

                loop_tasks.append((variant, task))
        else:
            # Fallback to cartesian product
            mode_tasks = []
            if request.generate_standard:
                mode_tasks.append({"suffix": "", "daf_mode": False, "custom_mode": False, "item_merged_mode": False, "name": "Standard Invoice"})
            if request.generate_custom:
                mode_tasks.append({"suffix": "_Custom", "daf_mode": False, "custom_mode": True, "item_merged_mode": False, "name": "Custom Invoice"})
            if request.generate_daf:
                mode_tasks.append({"suffix": "_DAF", "daf_mode": True, "custom_mode": False, "item_merged_mode": False, "name": "DAF Invoice"})
            if request.generate_item_merged:
                mode_tasks.append({"suffix": "_ItemMerged", "daf_mode": False, "custom_mode": False, "item_merged_mode": True, "name": "Item-Merged Invoice"})

            variant_tasks = []
            resolver = InvoiceAssetResolver(
                base_config_dir=sys_config.registry_dir,
                base_template_dir=sys_config.templates_dir
            )
            all_variants = resolver.resolve_all_variants(str(json_path_obj))
            variant_map = {v["suffix"]: v for v in all_variants}

            if request.generate_kh and "_KH" in variant_map:
                variant_tasks.append(variant_map["_KH"])
            if request.generate_vn and "_VN" in variant_map:
                variant_tasks.append(variant_map["_VN"])

            if not variant_tasks:
                if "_KH" in variant_map:
                    variant_tasks.append(variant_map["_KH"])
                else:
                    variant_tasks = [{"suffix": "", "config_path": None, "template_path": None}]

            for variant in variant_tasks:
                for task in mode_tasks:
                    loop_tasks.append((variant, task))

        if not loop_tasks:
             return JSONResponse(status_code=400, content={"error": "No invoice type selected."})

        # Final loop
        with tempfile.TemporaryDirectory(prefix="invoice_gen_tmp_") as tmpdir:
            base_output_dir = Path(tmpdir)
            for variant, task in loop_tasks:
                variant_suffix = variant["suffix"]
                try:
                    filename = f"{request.identifier}_Invoice{variant_suffix}{task['suffix']}.xlsx"
                    output_path = base_output_dir / filename

                    from core.invoice_generator.generate_invoice import GenerationOptions
                    gen_options = GenerationOptions(
                        daf_mode=task["daf_mode"],
                        custom_mode=task["custom_mode"],
                        item_merged_mode=task.get("item_merged_mode", False),
                        enable_auto_fit=request.auto_fit,
                        split_sheets=request.split_sheets,
                        return_bytes=True,
                        explicit_config_data=variant.get("config_data"),
                        explicit_template_json_data=variant.get("template_json_data"),
                        explicit_template_xlsx_bytes=variant.get("template_xlsx_bytes")
                    )

                    result = orchestrator.generate_invoice(
                        json_path=json_path_obj,
                        output_path=output_path,
                        template_dir=template_dir,
                        config_dir=config_dir,
                        explicit_config_path=Path(variant["config_path"]) if variant.get("config_path") else None,
                        explicit_template_path=Path(variant["template_path"]) if variant.get("template_path") else None,
                        input_data_dict=doc,
                        options=gen_options
                    )
                    
                    if result:
                        if isinstance(result, list):
                            for fname, fbytes in result:
                                results.append(fname)
                                generated_files.append((fname, fbytes))
                        else:
                            fname, fbytes = result
                            results.append(fname)
                            generated_files.append((fname, fbytes))
                        processed_any = True
                except Exception as e:
                    task_name = f"{variant_suffix.lstrip('_')} {task['name']}" if variant_suffix else task['name']
                    logger.error(f"Failed to generate {task_name}: {e}", exc_info=True)
                    errors.append(f"Failed to generate {task_name}: {str(e)}")

        if not processed_any:
            if not errors:
                return JSONResponse(status_code=400, content={
                    "error": "No files generated",
                    "details": []
                })

            status_code = 500
            config_errors = [str(err) for err in errors if "CRITICAL: No 'header_row'" in str(err)]
            if config_errors:
                status_code = 422
                error_message = next((line.strip() for line in config_errors[0].splitlines() if "CRITICAL:" in line), config_errors[0].splitlines()[0].strip())
            else:
                error_message = errors[0].splitlines()[0].strip()

            return JSONResponse(status_code=status_code, content={
                "error": error_message, 
                "details": errors
            })

        final_payload_files = orchestrator.package_files(generated_files, request.identifier)
            
        # Read the final saved JSON back to send as metadata to the frontend
        serialized_metadata = {}
        metadata_error = None
        if json_path_obj.exists():
            try:
                with open(json_path_obj, 'r', encoding='utf-8') as f:
                    serialized_metadata = json.load(f)
            except Exception as e:
                metadata_error = f"Metadata read failed: {str(e)}"
                logger.error(f"Failed to read back metadata from {json_path_obj}: {e}")
        else:
            metadata_error = f"Metadata file missing after generation: {json_path_obj.name}"
            logger.warning(metadata_error)

        return {
            "status": "completed",
            "output_paths": results,
            "message": f"Generated {len(results)} invoices.",
            "files": final_payload_files,
            "errors": errors if errors else None,
            "metadata": serialized_metadata,
            "metadata_error": metadata_error  # None on success; non-null means footer_data will be missing
        }
    except Exception as e:
        logger.error("Invoice generation failed", exc_info=True)
        return JSONResponse(status_code=500, content={
            "error": f"Internal server error during invoice generation: {str(e)}",
            "details": [str(e)],
            "step": "Invoice Generation"
        })
