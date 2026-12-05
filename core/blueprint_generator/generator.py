"""
Auto Bundle Generator - Main orchestrator for automatic config generation.

This is the main entry point that:
1. Takes an Excel template file
2. Analyzes its structure
3. Generates a complete blueprint bundle (config dict, template JSON, XLSX bytes) in memory
"""

import logging
import json
from pathlib import Path
from typing import Optional, Tuple, Dict, Any
from io import BytesIO
from dataclasses import dataclass

import openpyxl

from core.utils.clock import timestamp as ict_timestamp
from core.utils.loop_profiler import loop_profiler

from .internal.scanner import WorkbookScanner, TemplateAnalysisResult
from .internal.builder import BlueprintBuilder
from .internal.validator import BlueprintValidator
from .internal.template_cleaner import TemplateCleaner
from .column_registry import ColumnRegistry

logger = logging.getLogger(__name__)


@dataclass
class BlueprintGenerationOptions:
    custom_prefix: Optional[str] = None
    runtime_mappings: Optional[Dict[str, str]] = None
    fallback_mappings: Optional[Dict[str, str]] = None
    pricing_mode: str = "standard"
    ignore_missing_description: bool = False
    existing_template_json: Optional[Dict[str, Any]] = None


class BlueprintGenerator:
    """
    Main class for automatic blueprint (config + template) generation.

    Usage:
        generator = BlueprintGenerator()
        bundle, template_json, xlsx_bytes = generator.generate("path/to/template.xlsx")
    """

    def __init__(self):
        """Initialize the generator."""
        self.scanner = WorkbookScanner()
        self.builder = BlueprintBuilder()
        self.validator = BlueprintValidator()

        # Set Logger
        self.logger = logging.getLogger(self.__class__.__name__)
        
    def _load_mapping_config(self) -> Dict[str, Any]:
        """Load the user-defined mapping configuration."""
        try:
            from core.database.db_manager import get_global_mapping_config
            return get_global_mapping_config()
        except Exception as e:
            self.logger.warning(f"Failed to load mapping config from DB: {e}")
        return {}

    def analyze(self, template_path: str, legacy_format: bool = True, ignore_missing_description: bool = False) -> str:
        """
        Analyze template and return JSON string (for frontend integration).
        """
        path = Path(template_path)
        if not path.exists():
             raise FileNotFoundError(f"Template not found: {template_path}")
             
        mapping_config = self._prepare_mapping_config(None, ignore_missing_description)
        registry = ColumnRegistry.from_mapping_config(mapping_config)
        
        analysis = self.scanner.scan_template(
            str(path), mapping_config=mapping_config, registry=registry
        )
        result = json.dumps(analysis.to_legacy_dict(), indent=2, ensure_ascii=False)
        
        # --- Profiler Report ---
        loop_profiler.report(title=f"Blueprint Analyze Profiler — {path.name}")
        loop_profiler.reset()
        
        return result
    
    def generate(
        self,
        template_path: str,
        options: Optional[BlueprintGenerationOptions] = None,
    ) -> Tuple[Dict[str, Any], Dict[str, Any], bytes]:
        """
        Generate bundle config, template layout JSON, and cleaned XLSX bytes.
        """
        if options is None:
            options = BlueprintGenerationOptions()

        path = Path(template_path)
        if not path.exists():
            raise FileNotFoundError(f"Template not found: {template_path}")
        
        self.logger.info(f"Starting blueprint generation flow for: {path.name}")
        
        # Step 0: Load workbook
        wb = self._load_workbook_file(path)
        
        # Step 1: Prepare mapping config and scan
        mapping_config = self._prepare_mapping_config(options.runtime_mappings, options.ignore_missing_description)
        registry = ColumnRegistry.from_mapping_config(mapping_config)
        
        self.logger.info("Scanning template structure...")
        analysis = self.scanner.scan_template(
            str(path), mapping_config=mapping_config, workbook=wb, registry=registry
        )
        
        # Log scan warnings
        if analysis.warnings:
            self.logger.warning("Blueprint Generation Warnings:")
            for msg in analysis.warnings:
                self.logger.warning(f"  - {msg}")

        self._print_analysis_summary(analysis)
        
        # Step 1b: Validate column mapping conflicts
        self.logger.debug("Validating column mappings for conflicts...")
        self._validate_column_mappings(analysis)
        
        # Step 2: Build bundle config
        self.logger.debug("Building blueprint configuration...")
        bundle = self._assemble_blueprint_bundle(
            analysis, options.pricing_mode, options.custom_prefix, options.fallback_mappings, registry=registry
        )
        
        # Step 2b: Validate Config Structure
        self.logger.debug("Validating configuration structure...")
        self._validate_bundle_structure(bundle)
        
        # Step 3: Compile layout and clean template assets
        self.logger.debug("Sanitizing Excel template...")
        template_doc, template_xlsx_bytes = self._compile_template_assets(
            wb, analysis, path, options.existing_template_json
        )
        
        # Step 4: Return compiled assets in memory
        loop_profiler.report(title=f"Blueprint Generate Profiler — {path.name}")
        loop_profiler.reset()
        return bundle, template_doc.to_dict(), template_xlsx_bytes

    def _load_workbook_file(self, template_path: Path) -> openpyxl.Workbook:
        """Load Workbook from Excel template path."""
        self.logger.info(f"Loading template workbook: {template_path.name}")
        try:
            return openpyxl.load_workbook(template_path, data_only=False)
        except Exception as e:
            self.logger.error(f"Failed to load workbook: {e}")
            raise e

    def _prepare_mapping_config(self, runtime_mappings: Optional[Dict[str, str]], ignore_missing_description: bool) -> Dict[str, Any]:
        """Load and merge global mapping configurations with user runtime mappings."""
        try:
            mapping_config = self._load_mapping_config()
        except Exception as e:
            self.logger.error(f"Failed to load mapping config: {e}")
            raise e
            
        if ignore_missing_description:
            mapping_config["ignore_missing_description"] = True
            
        if runtime_mappings:
            self.logger.info(f"   Using {len(runtime_mappings)} runtime column mappings: {runtime_mappings}")
            htm = mapping_config.get("header_text_mappings")
            if isinstance(htm, dict) and "mappings" in htm and isinstance(htm["mappings"], dict):
                htm["mappings"].update(runtime_mappings)
            elif isinstance(htm, dict):
                htm.update(runtime_mappings)
            else:
                mapping_config["header_text_mappings"] = dict(runtime_mappings)
            
        return mapping_config

    def _validate_column_mappings(self, analysis: TemplateAnalysisResult):
        """Validate column mappings for duplicates or overlapping definitions across sheets."""
        conflict_details = []
        for sheet in analysis.sheets:
            id_to_headers = {}
            for col in sheet.columns:
                if not col.children:
                    if col.id not in id_to_headers:
                        id_to_headers[col.id] = set()
                    id_to_headers[col.id].add(col.header.strip().lower())
                
                for child in col.children:
                    if child.id not in id_to_headers:
                        id_to_headers[child.id] = set()
                    id_to_headers[child.id].add(child.header.strip().lower())
                    
            for col_id, headers in id_to_headers.items():
                if len(headers) > 1 and col_id and not str(col_id).startswith("col_unknown") and col_id != "col_static":
                    msg = f"Sheet '{sheet.name}': ID '{col_id}' is mapped to distinct headers {headers}"
                    self.logger.error(f"❌ MAPPING CONFLICT: {msg}")
                    conflict_details.append(msg)
                    
        if conflict_details:
            details_str = " | ".join(conflict_details)
            raise ValueError(f"Mapping conflicts detected: {details_str}. Please fix global mappings via the database or the template.")

    def _assemble_blueprint_bundle(
        self,
        analysis: TemplateAnalysisResult,
        pricing_mode: str,
        custom_prefix: Optional[str],
        fallback_mappings: Optional[Dict[str, str]] = None,
        registry: Optional[ColumnRegistry] = None,
    ) -> Dict[str, Any]:
        """Compile scanned template analysis into standard blueprint configuration dict."""
        bundle = self.builder.build_config(
            analysis, fallback_mappings=fallback_mappings, registry=registry
        )
        bundle["table_info"] = self._build_table_info(analysis)
        
        effective_prefix = custom_prefix if custom_prefix else analysis.customer_code
        if "_meta" in bundle:
            bundle["_meta"]["customer"] = effective_prefix
            bundle["_meta"]["pricing_mode"] = pricing_mode
            
        return bundle

    def _validate_bundle_structure(self, bundle: dict):
        """Validate config structure against default master specifications."""
        validation_errors = self.validator.validate(bundle)
        if validation_errors:
            self.logger.warning("⚠️  Config Validation Warnings (Deviation from Ideal Master Config):")
            for err in validation_errors:
                self.logger.warning(f"   ❌ ISSUE:  {err.get('issue')}")
                self.logger.warning(f"      DETAIL: {err.get('detail')}")
                self.logger.warning(f"      FIX:    {err.get('fix')}")
        else:
             self.logger.info("✅ Config validation passed (Matches Ideal Structure).")

    def _compile_template_assets(self, wb: openpyxl.Workbook, analysis: TemplateAnalysisResult, 
                                 template_path: Path, existing_template_json: Optional[Dict[str, Any]] = None) -> Tuple[Any, bytes]:
        """Sanitize workbook template and build TemplateDocument and XLSX bytes."""
        from core.models.template_document import TemplateDocument, TemplateFingerprint, TemplateLayout

        layouts: Dict[str, TemplateLayout] = {}
        for sheet_analysis in analysis.sheets:
            if sheet_analysis.static_layout:
                layouts[sheet_analysis.name] = sheet_analysis.static_layout
            else:
                self.logger.warning(f"  Missing static layout for sheet: {sheet_analysis.name}")

        cleaner = TemplateCleaner()
        cleaned_wb = cleaner.clean_template(wb, [sheet.name for sheet in analysis.sheets])

        preserved_notes = self._merge_existing_overrides(layouts, existing_template_json)

        template_doc = TemplateDocument(
            fingerprint=TemplateFingerprint(
                source_file=template_path.name,
                created_at=ict_timestamp(),
            ),
            template_layout=layouts,
            notes=preserved_notes if preserved_notes else None,
        )

        virtual_file = BytesIO()
        try:
            cleaned_wb.save(virtual_file)
            template_xlsx_bytes = virtual_file.getvalue()
        except Exception as e:
            self.logger.error(f"Failed to save cleaned template to memory: {e}")
            with open(template_path, "rb") as f:
                template_xlsx_bytes = f.read()

        return template_doc, template_xlsx_bytes

    def _merge_existing_overrides(
        self,
        layouts: Dict[str, Any],
        existing_template_json: Optional[Dict[str, Any]],
    ) -> Optional[str]:
        """
        Carry over mode-dependent overrides ({"default", "standard", "daf"}) and
        saved notes from an existing template JSON onto `layouts`.
        """
        if existing_template_json is None:
            return None

        try:
            from core.models.template_document import TemplateDocument

            previous_doc = TemplateDocument.from_dict(existing_template_json)
            preserved_notes = previous_doc.notes

            override_count = 0
            for sheet_name, previous_layout in previous_doc.template_layout.items():
                new_layout = layouts.get(sheet_name)
                if not new_layout:
                    continue

                overrides_by_cell = {}
                for section, rows in (
                    ("header", previous_layout.header_rows),
                    ("footer", previous_layout.footer_rows),
                ):
                    for row in rows:
                        for cell in row.cells:
                            if isinstance(cell.value, dict):
                                overrides_by_cell[(section, row.relative_index, cell.col_index)] = cell.value

                for section, rows in (
                    ("header", new_layout.header_rows),
                    ("footer", new_layout.footer_rows),
                ):
                    for row in rows:
                        for cell in row.cells:
                            key = (section, row.relative_index, cell.col_index)
                            if key not in overrides_by_cell:
                                continue

                            previous_overrides = overrides_by_cell[key]
                            current_value = cell.value
                            if isinstance(current_value, dict):
                                default_value = current_value.get("default", "")
                            elif current_value is not None:
                                default_value = current_value
                            else:
                                default_value = ""

                            merged_value = {"default": default_value}
                            if "standard" in previous_overrides:
                                merged_value["standard"] = previous_overrides["standard"]
                            if "daf" in previous_overrides:
                                merged_value["daf"] = previous_overrides["daf"]
                            cell.value = merged_value
                            override_count += 1

            if override_count > 0:
                self.logger.info(f"   [Override Preservation] Merged {override_count} user overrides from existing template.")
            else:
                self.logger.info("   [Override Preservation] No user overrides found to preserve.")

            return preserved_notes
        except Exception as e:
            self.logger.warning(f"   [Override Preservation] Could not merge old overrides: {e}")
            return None
    
    def _build_table_info(
        self,
        analysis: TemplateAnalysisResult,
    ) -> Dict[str, Any]:
        """
        Build the table_info summary index from the analysis result.

        This is a flat summary of key template metadata for quick API access.
        """
        hs_code = None

        sheets_ordered = sorted(
            analysis.sheets,
            key=lambda s: s.name.lower() == "packing list",
            reverse=True
        )
        for sheet in sheets_ordered:
            if sheet.footer_info and sheet.footer_info.hs_code_text:
                hs_code = sheet.footer_info.hs_code_text
                break

        return {
            "hs_code": hs_code
        }

    def _print_analysis_summary(self, analysis: TemplateAnalysisResult):
        """Print summary of template analysis."""
        self.logger.info(f"Blueprint analysis: '{analysis.customer_code}' ({len(analysis.sheets)} sheet(s))")
        for sheet in analysis.sheets:
            self.logger.info(f"  [{sheet.name}] Header row: {sheet.header_row}, Columns: {len(sheet.columns)}")
            for col in sheet.columns:
                children_info = f" ({len(col.children)} children)" if col.children else ""
                self.logger.debug(f"    - {col.id}: '{col.header}'{children_info}")
