import json
import logging
import copy
from pathlib import Path
from typing import Dict, List, Optional, Any
from sqlalchemy.orm import Session

from core.orchestrator import Orchestrator
from core.services.mapping_service import MappingService
from core.database.repositories import BlueprintRepository
from core.utils.storage import TempFileStorage

logger = logging.getLogger(__name__)

class BlueprintService:
    """
    Service layer handles business logic for blueprint template uploading, 
    scanning, parsing, manual mapping configurations, bundle generation,
    and repository database operations.
    """

    def __init__(self, db: Session):
        self.db = db
        self.orchestrator = Orchestrator()
        self.mapping_service = MappingService(db)
        self.repository = BlueprintRepository(db)

    def scan_and_analyze_template(self, filename: str, file_stream) -> Dict[str, Any]:
        """
        Saves the uploaded Excel template, scans it using Orchestrator.analyze_template,
        and extracts any unrecognized column headers or footers.
        """
        file_path = TempFileStorage.get_temp_path(filename, prefix="scan")
        file_token = file_path.name
        
        TempFileStorage.save_file(file_stream, file_path)
            
        try:
            analysis_json_str = self.orchestrator.analyze_template(file_path)
            analysis = json.loads(analysis_json_str)
            
            unknown_headers = []
            unconfirmed_footers = []
            
            for sheet in analysis.get("sheets", []):
                for header in sheet.get("header_positions", []):
                    col_id = header.get("col_id")
                    if col_id and col_id.startswith("col_unknown"):
                        unknown_headers.append(header.get("keyword"))
                
                uf = sheet.get("unconfirmed_footer")
                if uf:
                    unconfirmed_footers.append(uf)
            
            # Deduplicate items
            unknown_headers = list(set(unknown_headers))
            unconfirmed_footers = list(set(unconfirmed_footers))
            
            unrecognized_sheets = analysis.get("unrecognized_sheets", [])
            status = "needs_mapping" if (unknown_headers or unconfirmed_footers) else "clean"
            
            return {
                "status": status,
                "file_token": file_token,
                "unknown_headers": unknown_headers,
                "unconfirmed_footers": unconfirmed_footers,
                "unrecognized_sheets": unrecognized_sheets,
                "warnings": analysis.get("warnings", []),
                "preview_analysis": analysis
            }
        except Exception as e:
            # Clean up file if parsing fails
            TempFileStorage.delete_file(file_path)
            raise e

    def analyze_template_legacy(self, filename: str, file_stream, ignore_missing_description: bool = False) -> Dict[str, Any]:
        """
        Saves the template Excel and parses missing headers and footers to match the legacy
        endpoints in templates router.
        """
        file_path = TempFileStorage.get_temp_path(filename)
        safe_filename = file_path.name
        
        TempFileStorage.save_file(file_stream, file_path)
            
        try:
            analysis_json_str = self.orchestrator.analyze_template(
                file_path, legacy_format=True, ignore_missing_description=ignore_missing_description
            )
            analysis = json.loads(analysis_json_str)
            
            missing_headers, missing_footers = self._extract_legacy_missing_headers_and_footers(analysis)
            
            return {
                "missing_headers": missing_headers,
                "missing_footers": missing_footers,
                "unrecognized_sheets": analysis.get("unrecognized_sheets", []),
                "warnings": analysis.get("warnings", []),
                "temp_filename": safe_filename,
                "suggested_prefix": safe_filename.split('.')[0]
            }
        except Exception as e:
            # Clean up intermediate file only on analysis failure
            TempFileStorage.delete_file(file_path)
            raise e

    def analyze_template_existing(self, filename: str, ignore_missing_description: bool = False) -> Dict[str, Any]:
        from api.routers.upload import get_source_folder
        folder = get_source_folder(self.db)
        src_file_path = folder / Path(filename).name
        if not src_file_path.exists() or not src_file_path.is_file():
            raise FileNotFoundError(f"File not found in source folder: {filename}")
        
        file_path = TempFileStorage.get_temp_path(filename)
        safe_filename = file_path.name
        
        if src_file_path.resolve() != file_path.resolve():
            with open(src_file_path, "rb") as f_in:
                TempFileStorage.save_file(f_in, file_path)
            
        try:
            analysis_json_str = self.orchestrator.analyze_template(
                file_path, legacy_format=True, ignore_missing_description=ignore_missing_description
            )
            analysis = json.loads(analysis_json_str)
            
            missing_headers, missing_footers = self._extract_legacy_missing_headers_and_footers(analysis)
            
            return {
                "missing_headers": missing_headers,
                "missing_footers": missing_footers,
                "unrecognized_sheets": analysis.get("unrecognized_sheets", []),
                "warnings": analysis.get("warnings", []),
                "temp_filename": safe_filename,
                "suggested_prefix": safe_filename.split('.')[0]
            }
        except Exception as e:
            if src_file_path.resolve() != file_path.resolve():
                TempFileStorage.delete_file(file_path)
            raise e

    def generate_blueprint(
        self,
        file_token: str,
        customer_code: str,
        locale: str,
        mappings: Dict[str, Any],
        footer_mappings: List[str],
        pricing_mode: str = "standard",
        ignore_missing_description: bool = False,
        bundle_dir_name: str = ""
    ) -> Dict[str, Any]:
        """
        Unifies mapping updates, configurations generation, and saves the final template output 
        to database. Cleans up temp upload and cache folders.
        """
        file_path = TempFileStorage.get_temp_path(file_token)
        
        if not file_path.exists():
            raise FileNotFoundError("Temporary template file expired or invalid. Please re-scan.")
            
        try:
            # Extract raw header_text_mappings and fallback_mappings
            header_text_mappings = {
                k: (v.get("col_id") if isinstance(v, dict) else v)
                for k, v in mappings.items()
            } if mappings else {}

            filtered_mappings = {
                k: v for k, v in header_text_mappings.items()
                if v and isinstance(v, str) and not str(v).startswith("col_unknown") and v != "col_unknown"
            } if header_text_mappings else {}

            fallback_mappings = {
                str(v["col_id"]).strip(): str(v["fallback"]).strip()
                for k, v in mappings.items()
                if isinstance(v, dict)
                and v.get("col_id")
                and not str(v.get("col_id")).startswith("col_unknown")
                and v.get("fallback") is not None
                and str(v.get("fallback")).strip() != ""
            } if mappings else {}

            # 1. Update/Merge Column, Footer, and Fallback mappings dynamically in global config in a single batch
            if filtered_mappings or footer_mappings or fallback_mappings:
                from core.database.db_manager import (
                    get_global_mapping_config, save_global_mapping_config,
                    GlobalMapColumn
                )

                # Ensure any custom col_id in mappings is registered in GlobalMapColumn if not present
                for col_id in set(filtered_mappings.values()):
                    col_exists = self.db.query(GlobalMapColumn).filter_by(col_id=col_id).first()
                    if not col_exists:
                        self.db.add(GlobalMapColumn(col_id=col_id, excel_format="@"))
                self.db.flush()

                data = get_global_mapping_config(self.db)
                updated = False
                
                if filtered_mappings:
                    if "header_text_mappings" not in data or not isinstance(data["header_text_mappings"], dict):
                        data["header_text_mappings"] = {}
                    data["header_text_mappings"].update(filtered_mappings)

                    if "shipping_header_map" not in data:
                        data["shipping_header_map"] = {}
                    for raw_kw, col_id in filtered_mappings.items():
                        if col_id not in data["shipping_header_map"]:
                            data["shipping_header_map"][col_id] = {
                                "keywords": [raw_kw.lower()],
                                "format": "@"
                            }
                    updated = True

                if footer_mappings:
                    if "footer_label_mappings" not in data:
                        data["footer_label_mappings"] = {"keywords": []}
                    existing_footers = data["footer_label_mappings"].get("keywords", [])
                    for fm in footer_mappings:
                        if fm not in existing_footers:
                            existing_footers.append(fm)
                    data["footer_label_mappings"]["keywords"] = existing_footers
                    updated = True

                if fallback_mappings:
                    if "fallback_strategies" not in data:
                        data["fallback_strategies"] = {}
                    data["fallback_strategies"].update(fallback_mappings)
                    updated = True

                if updated:
                    save_global_mapping_config(data, self.db)

            # 3. Retrieve any existing layout JSON configuration to preserve user custom changes
            existing_template_json = None
            existing = self.repository.get_blueprint(customer_code, locale)
            if existing:
                existing_template_json = existing.template_json
                
            # 4. Generate Blueprint config and spreadsheet bundle via Orchestrator
            config_data, template_json_data, template_xlsx_bytes = self.orchestrator.generate_blueprint_bundle(
                template_path=file_path,
                custom_prefix=customer_code,
                runtime_mappings=filtered_mappings if filtered_mappings else None,
                fallback_mappings=fallback_mappings if fallback_mappings else None,
                pricing_mode=pricing_mode,
                ignore_missing_description=ignore_missing_description,
                existing_template_json=existing_template_json
            )
            
            # 5. Save generated configuration and binaries to repositories db
            self.repository.save_blueprint(
                customer_code=customer_code,
                locale=locale,
                config_data=config_data,
                template_json_data=template_json_data,
                xlsx_bytes=template_xlsx_bytes,
                filename=f"{customer_code}_{locale}.xlsx"
            )
            
            # 6. Clear runtime cache folder for this specific customer
            TempFileStorage.clear_runtime_cache(customer_code, locale)
            
            return {
                "status": "success",
                "message": f"Blueprint generated and saved to database for {customer_code}"
            }
            
        except Exception:
            self.db.rollback()
            raise
        finally:
            # Clean up the uploaded Excel file now that the blueprint is generated/failed
            TempFileStorage.delete_file(file_path)

    @staticmethod
    def get_mapping_options(db: Optional[Session] = None) -> List[Dict[str, str]]:
        """
        Return list of valid system columns for mapping.
        """
        from core.blueprint_generator.column_registry import ColumnRegistry

        registry = ColumnRegistry.from_db(db)
        options = []
        # Sort by ID
        sorted_cols = sorted(registry.columns.values(), key=lambda c: c.id)
        
        for col in sorted_cols:
            options.append({
                "id": col.id,
                "label": BlueprintService._format_label(col.id),
                "description": f"Internal ID: {col.id}"
            })
            
        return options

    @staticmethod
    def _format_label(col_id: str) -> str:
        """col_qty_pcs -> Qty Pcs"""
        return col_id.replace("col_", "").replace("_", " ").title()

    # --- Internal Helpers ---

    def _get_header_suggestions(self, header_text: str) -> str:
        header_lower = (header_text or "").lower()
        suggestions = {
            "col_po": ['p.o', 'po'], 
            "col_item": ['item', 'no.'], 
            "col_desc": ['description', 'desc'],
            "col_qty_sf": ['quantity', 'qty'], 
            "col_unit_price": ['unit', 'price'], 
            "col_amount": ['amount', 'total', 'value'],
            "col_net": ['n.w', 'net'], 
            "col_gross": ['g.w', 'gross'], 
            "col_cbm": ['cbm'],
            "col_pallet": ['pallet'], 
            "col_remarks": ['remarks', 'notes'], 
            "col_static": ['mark', 'note']
        }
        for col_id, keywords in suggestions.items():
            if any(word in header_lower for word in keywords):
                return col_id
        return "col_unknown"

    def _extract_legacy_missing_headers_and_footers(self, analysis_data: dict) -> tuple:
        missing_headers = []
        missing_footers = []
        
        for sheet in analysis_data.get('sheets', []):
            for header_pos in sheet.get('header_positions', []):
                col_id = header_pos.get('col_id', '')
                header_text = header_pos.get('keyword', '')
                if col_id.startswith("col_unknown"):
                    missing_headers.append({
                        "text": header_text, 
                        "suggestion": self._get_header_suggestions(header_text)
                    })
                    
            uf = sheet.get("unconfirmed_footer")
            if uf:
                missing_footers.append(uf)
                
        return missing_headers, list(set(missing_footers))

    def list_blueprints(self) -> List[Dict[str, Any]]:
        import datetime
        from core.models.template_document import TemplateDocument

        rows = self.repository.get_all_blueprints()
        templates = []
        for row in rows:
            try:
                doc = TemplateDocument.from_dict(row.template_json)
                source = doc.fingerprint.source_file or "Unknown"
                templates.append({
                    "name": f"{row.customer_code}_{row.locale}",
                    "customer_code": row.customer_code,
                    "locale": row.locale,
                    "bundle_name": row.customer_code,
                    "modified": row.updated_at.isoformat() if row.updated_at else datetime.datetime.now().isoformat(),
                    "source_file": source
                })
            except Exception:
                logger.exception(f"Failed to parse DB blueprint {row.customer_code}_{row.locale}")
        return templates

    def view_blueprint(self, customer_code: str, locale: str = "KH") -> Optional[Dict[str, Any]]:
        from core.models.template_document import TemplateDocument

        row = self.repository.get_blueprint(customer_code, locale)
        if not row:
            return None

        doc = TemplateDocument.from_dict(row.template_json)
        data = doc.to_dict()
        config_data = copy.deepcopy(row.config_json)
        layout_bundle = config_data.get("layout_bundle", {})

        # Derive fallback_description from the single source of truth in layout_bundle
        fallback_description = None
        sheet_items = [
            (name, conf)
            for name, conf in layout_bundle.items()
            if name != "defaults" and isinstance(conf, dict)
        ]
        sheet_items.sort(key=lambda item: item[0].lower() == "packing list", reverse=True)
        for _, sheet_conf in sheet_items:
            col_desc_rule = sheet_conf.get("data_flow", {}).get("mappings", {}).get("col_desc")
            if isinstance(col_desc_rule, dict) and col_desc_rule.get("fallback"):
                fallback_description = col_desc_rule["fallback"]
                break

        info = dict(config_data.get("table_info", {}))
        if fallback_description is not None:
            info["fallback_description"] = fallback_description
        else:
            info.pop("fallback_description", None)
        if info:
            if "table_info" not in data:
                data["table_info"] = {}
            data["table_info"].update(info)

        # Inject column mappings so the frontend knows exactly which column is mapped to which system ID
        from core.blueprint_generator.column_registry import ColumnRegistry
        registry = ColumnRegistry.from_db(self.db)
        column_mappings = {}
        for sheet_name, sheet_conf in layout_bundle.items():
            if not isinstance(sheet_conf, dict):
                continue
            cols = sheet_conf.get("structure", {}).get("columns", [])
            sheet_cols = []
            for c in cols:
                if not isinstance(c, dict):
                    continue
                col_id = c.get("id")
                schema_col = registry.columns.get(col_id)
                width = c.get("width") or (schema_col.width if schema_col else 15.0)
                sheet_cols.append({
                    "id": col_id,
                    "header": c.get("header"),
                    "width": width,
                    "format": c.get("format", "@")
                })
            column_mappings[sheet_name] = sheet_cols
        data["column_mappings"] = column_mappings

        # Inject parsed client profile so the Template Inspector can display it
        from core.invoice_generator.extractors.template_client_profile_parser import TemplateClientProfileParser
        from openpyxl.utils import get_column_letter

        invoice_layout = doc.template_layout.get("Invoice")
        if invoice_layout:
            header_content = {}
            for row_obj in invoice_layout.header_rows:
                r_idx = row_obj.relative_index + 1
                for cell in row_obj.cells:
                    if cell.value is not None:
                        coord = f"{get_column_letter(cell.col_index)}{r_idx}"
                        header_content[coord] = cell.value

            if header_content:
                parser = TemplateClientProfileParser(header_content)
                data["client_profile"] = {
                    "fullname": parser.get_client_fullname(),
                    "address":  parser.get_client_address(),
                    "contact":  parser.get_client_contact(),
                    "shipping": parser.get_shipping_method(),
                }
        return data

    def update_blueprint_cell(self, customer_code: str, locale: str, sheet_name: str, cell_address: str, overrides: Dict[str, str]) -> bool:
        from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
        from core.models.cell import UnitRow, UnitCell
        from core.models.template_document import TemplateDocument

        row = self.repository.get_blueprint(customer_code, locale)
        if not row:
            return False

        doc = TemplateDocument.from_dict(row.template_json)
        layout = doc.template_layout.get(sheet_name)
        if not layout:
            return False

        try:
            col_letter, row_val = coordinate_from_string(cell_address)
            col_idx = column_index_from_string(col_letter)
        except Exception:
            return False

        max_header_r = max((r.relative_index + 1 for r in layout.header_rows), default=0)
        is_f = row_val > max_header_r

        if is_f:
            rel = row_val - max_header_r - 1
            # Find or create UnitRow in footer_rows
            row_item = next((r for r in layout.footer_rows if r.relative_index == rel), None)
            if not row_item:
                row_item = UnitRow(relative_index=rel, cells=[])
                layout.footer_rows.append(row_item)
                layout.footer_rows.sort(key=lambda r: r.relative_index)
            
            # Find or create UnitCell
            cell = next((c for c in row_item.cells if c.col_index == col_idx), None)
            if not cell:
                cell = UnitCell(col_index=col_idx)
                row_item.cells.append(cell)
                row_item.cells.sort(key=lambda c: c.col_index)
        else:
            rel = row_val - 1
            # Find or create UnitRow in header_rows
            row_item = next((r for r in layout.header_rows if r.relative_index == rel), None)
            if not row_item:
                row_item = UnitRow(relative_index=rel, cells=[])
                layout.header_rows.append(row_item)
                layout.header_rows.sort(key=lambda r: r.relative_index)
            
            # Find or create UnitCell
            cell = next((c for c in row_item.cells if c.col_index == col_idx), None)
            if not cell:
                cell = UnitCell(col_index=col_idx)
                row_item.cells.append(cell)
                row_item.cells.sort(key=lambda c: c.col_index)

        # Apply overrides
        val = cell.value
        curr_map = val if isinstance(val, dict) else {"default": str(val) if val is not None else ""}
        for m, v in overrides.items():
            if v is None or (isinstance(v, str) and not v.strip()):
                if m in curr_map:
                    del curr_map[m]
            else:
                curr_map[m] = v

        if len(curr_map) == 1 and "default" in curr_map:
            cell.value = curr_map["default"]
        elif not curr_map:
            cell.value = ""
        else:
            cell.value = curr_map

        # Save back to database representation
        row.template_json = doc.to_dict()
        self.db.commit()
        
        # Clear cache file so it regenerates from updated DB
        TempFileStorage.clear_runtime_cache(customer_code, locale)
        return True

    def update_blueprint_notes(self, customer_code: str, locale: str, notes: str) -> bool:
        from core.models.template_document import TemplateDocument

        row = self.repository.get_blueprint(customer_code, locale)
        if not row:
            return False

        doc = TemplateDocument.from_dict(row.template_json)
        doc.notes = notes
        row.template_json = doc.to_dict()
        self.db.commit()
        
        # Clear cache
        TempFileStorage.clear_runtime_cache(customer_code, locale)
        return True

    def delete_blueprint(self, customer_code: str, locale: str = "KH") -> bool:
        deleted = self.repository.delete_blueprint(customer_code, locale)
        if not deleted:
            return False
            
        # Clear cache
        TempFileStorage.clear_runtime_cache(customer_code, locale)
        return True
