# core/orchestrator.py
import sys
import os
from pathlib import Path
from typing import Dict, Optional, Tuple, Any, Union

# Import the logic directly!
from core.invoice_generator.generate_invoice import run_invoice_generation
from core.invoice_generator.models.request import InvoiceGenerationRequest, InvoicePathConfig, ExplicitOverrides
from core.data_parser.main import main as run_data_parser
from core.data_parser import ParseResult
from core.data_parser.data_processor import DataValidationError
from core.models import InvoiceDocument
from core.utils.snitch import snitch

class Orchestrator:
    """
    Service to orchestrate backend processes.
    Refactored to use direct python calls where possible.
    """

    def __init__(self):
        self.project_root = Path(__file__).parent.parent
        
    @snitch
    def process_excel_to_json(self, excel_path, output_dir: Path, input_filename_override: str = None, ignore_tare_warning: bool = False, ignore_cbm_warning: bool = False, parser_mode: str = "standard") -> ParseResult:
        """
        Directly calls the Data Parser library function.
        No more subprocess overhead.
        """
        try:
            # Call the refactored main function from data_parser
            # Returns ParseResult (unpacks as 2-tuple (json_path, identifier) and has .document)
            return run_data_parser(
                input_excel_override=excel_path if hasattr(excel_path, 'read') else str(excel_path),
                input_filename_override=input_filename_override,
                output_dir_override=str(output_dir),
                ignore_tare_warning=ignore_tare_warning,
                ignore_cbm_warning=ignore_cbm_warning,
                parser_mode=parser_mode
            )

        except DataValidationError:
            # User-facing validation errors pass through cleanly (no traceback wrapping)
            raise
        except Exception as e:
            raise RuntimeError("Data Parser Failed") from e

    @snitch
    def generate_invoice(self, 
                        json_path: Path, 
                        output_path: Path, 
                        template_dir: Path, 
                        config_dir: Path, 
                        explicit_config_path: Path = None,
                        explicit_template_path: Path = None,
                        input_data_dict: Optional[Union[Dict[str, Any], InvoiceDocument]] = None,
                        options = None):
        """
        Directly calls the Invoice Generator library function.
        No more subprocess overhead or serialization issues.
        """
        try:
            # CALLING DIRECTLY
            paths = InvoicePathConfig(
                input_data_path=json_path,
                output_path=output_path,
                template_dir=template_dir,
                config_dir=config_dir
            )
            overrides = ExplicitOverrides(
                explicit_config_path=explicit_config_path,
                explicit_template_path=explicit_template_path,
                input_data_dict=input_data_dict
            )
            req = InvoiceGenerationRequest(
                paths=paths,
                overrides=overrides,
                options=options
            )
            result = run_invoice_generation(req)
            return result

        except Exception as e:
            # Capture the full traceback for the UI to display
            import traceback
            tb = traceback.format_exc()
            raise RuntimeError(f"Invoice Generation Failed:\n{tb}") from e

    def package_files(self, generated_files, identifier: str) -> list:
        """
        Packages generated files into a list of file dictionaries.
        If there are multiple files, they are zipped together.
        """
        import base64
        final_payload_files = []
        if not generated_files:
            return final_payload_files
            
        if len(generated_files) == 1:
            fname, fbytes = generated_files[0]
            f_b64 = base64.b64encode(fbytes).decode('utf-8')
            final_payload_files.append({
                "filename": fname,
                "mime_type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                "content": f_b64
            })
        else:
            import zipfile
            import io
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for fname, fbytes in generated_files:
                    zf.writestr(fname, fbytes)
            zip_buffer.seek(0)
            zip_b64 = base64.b64encode(zip_buffer.read()).decode('utf-8')
            zip_name = f"Invoices_{identifier}.zip"
            final_payload_files.append({
                "filename": zip_name,
                "mime_type": "application/zip",
                "content": zip_b64
            })
        return final_payload_files

    # --- Blueprint / Template Management ---

    def analyze_template(self, template_path: Path, legacy_format: bool = True, ignore_missing_description: bool = False) -> str:
        """
        Wraps BlueprintGenerator.analyze.
        Returns the analysis result as a JSON string.
        """
        try:
            from core.blueprint_generator import BlueprintGenerator
            
            # Re-initialize generator to ensure fresh state
            generator = BlueprintGenerator(self.project_root)
            
            return generator.analyze(str(template_path), legacy_format=legacy_format, ignore_missing_description=ignore_missing_description)
            
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            raise RuntimeError(f"Template Analysis Failed:\n{tb}") from e

    def generate_blueprint_bundle(self, 
                                template_path: Path, 
                                output_dir: Optional[Path] = None, 
                                custom_prefix: str = None,
                                runtime_mappings: Dict[str, str] = None,
                                fallback_mappings: Optional[Dict[str, str]] = None,
                                bundle_dir_name: str = None,
                                pricing_mode: str = "standard",
                                ignore_missing_description: bool = False,
                                in_memory: bool = False,
                                existing_template_json: Optional[Dict[str, Any]] = None) -> Any:
        """
        Wraps BlueprintGenerator.generate.
        Generates the config and clean template bundle.
        """
        try:
            from core.blueprint_generator.generator import BlueprintGenerator, BlueprintGenerationOptions
            
            generator = BlueprintGenerator(self.project_root)
            
            options = BlueprintGenerationOptions(
                output_dir=str(output_dir) if output_dir else None,
                dry_run=False,
                custom_prefix=custom_prefix,
                runtime_mappings=runtime_mappings,
                fallback_mappings=fallback_mappings,
                bundle_dir_name=bundle_dir_name,
                pricing_mode=pricing_mode,
                ignore_missing_description=ignore_missing_description,
                in_memory=in_memory,
                existing_template_json=existing_template_json
            )
            
            result_path = generator.generate(
                template_path=str(template_path),
                options=options
            )
            
            return result_path
            
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            raise RuntimeError(f"Blueprint Generation Failed:\n{tb}") from e