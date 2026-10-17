# --- START OF FULL FILE: main.py ---
# --- Fixed datetime JSON serialization ---

import logging
import decimal
import os
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple, Union
import time # Added for timing operations

# --- Loop Profiler (non-invasive measurement) ---
from core.utils.loop_profiler import loop_profiler

# Import config directly
from . import config as cfg


from .excel_handler import ExcelHandler
from . import sheet_parser
from . import data_processor # Includes all processing functions
from core.models import InvoiceRow, InvoiceDocument
from .validation import DataValidationError, validate_data
from .util.exporter import export_invoice_data


class ParseResult(tuple):
    def __new__(cls, output_json_path: Path, input_stem: str, document: Optional[InvoiceDocument] = None):
        return super().__new__(cls, (output_json_path, input_stem))

    def __init__(self, output_json_path: Path, input_stem: str, document: Optional[InvoiceDocument] = None):
        self.output_json_path = output_json_path
        self.input_stem = input_stem
        self.document = document

# Use centralized logger - no basicConfig here
# Logging is configured by core.logger_config.setup_logging() at app startup
logger = logging.getLogger(__name__)

# --- Constants for Log Truncation ---
MAX_LOG_DICT_LEN = 3000 # Max length for printing large dicts in logs (for DEBUG)



# --- # (Serialization functions refactored and moved to core.data_parser.util.serializer.Serializer)

# <<< MODIFIED FUNCTION SIGNATURE >>>
# Import PipelineMonitor

from core.utils.pipeline_monitor import PipelineMonitor
from core.utils.snitch import snitch
from .util.io_helper import resolve_output_dir, prepare_input_source, validate_and_resolve_filepath

# ... (Previous code)

@snitch
def main(
    input_excel_override: Union[str, Any] = None,
    input_filename_override: str = None,
    output_dir_override: str = None,
    ignore_tare_warning: bool = False,
    ignore_cbm_warning: bool = False,
    parser_mode: str = "standard"
) -> ParseResult:
    """
    Main entry point for the invoice automation process.
    Refactored to be callable as a library function.
    """
    # 1. Determine Output Directory (Fast Fail)
    output_dir = resolve_output_dir(output_dir_override)

    # 2. Determine Input File (Prep for Monitor)
    input_filepath, input_name, is_buffer = prepare_input_source(
        input_excel_override, input_filename_override
    )
    
    # 3. Setup Monitor
    monitor_output_path = output_dir / f"{Path(input_name).stem}_parser.json"
    
    # WRAP EXECUTION
    with PipelineMonitor(monitor_output_path, step_name="Data Parser") as monitor:
        start_time = time.time()
        logging.debug("--- Starting Invoice Automation ---")
        monitor.update_logs("input_file", input_name) # Record inputs

        # -------------------------------------------------------------
        # Re-Validate Input File inside Monitor to capture errors
        # -------------------------------------------------------------
        if not is_buffer:
            try:
                script_dir = os.path.dirname(__file__)
                input_filepath = validate_and_resolve_filepath(
                    input_filepath, script_dir, has_override=bool(input_excel_override)
                )
            except Exception as e:
                step_name = "Configuration" if not input_excel_override else "Input File Check"
                monitor.log_process_item(step_name, status="error", error=e)
                raise
            input_filename = os.path.basename(input_filepath)
        else:
            input_filename = input_name

        logging.info(f"Processing workbook: {input_filename}")

        
        # ... [Rest of logic continues largely unchanged but inside this block] ...
        
        processed_tables: List[List[InvoiceRow]] = []
        all_tables_data: List[List[InvoiceRow]] = []
        aggregation_mode_used = "standard"

        # Determine Aggregation Strategy
        try:
            custom_prefixes = getattr(cfg, 'CUSTOM_AGGREGATION_WORKBOOK_PREFIXES', ())
            if isinstance(custom_prefixes, (list, tuple, set)):
                for prefix in custom_prefixes:
                    if input_filename.startswith(prefix):
                        aggregation_mode_used = "custom"
                        logging.info(f"Using CUSTOM aggregation (Prefix: {prefix})")
                        break
        except Exception as e:
            logging.error(f"Strategy determination error: {e}")
            monitor.log_warning(f"Aggregation strategy check failed: {e}")

        
        # --- PROCESSING STEPS ---
        try:
            source_name = getattr(input_filepath, 'name', 'in-memory buffer') if hasattr(input_filepath, 'read') else str(input_filepath)
            logging.debug(f"Loading workbook: {source_name}")
            with ExcelHandler(input_filepath) as handler:
                try:
                    sheet = handler.load_sheet(sheet_name=cfg.SHEET_NAME, data_only=True, fallback_to_active=True)
                except KeyError as e:
                    err = DataValidationError(
                        f"Worksheet '{cfg.SHEET_NAME}' not found in workbook '{source_name}'. {str(e)}"
                    )
                    monitor.log_process_item("Header Validation", status="error", error=err)
                    raise err from e
                actual_sheet_name = sheet.title
                smart_result = sheet_parser.find_and_map_smart_headers(sheet, parser_mode=parser_mode)
                if not smart_result:
                    err = RuntimeError("Smart header detection failed.")
                    monitor.log_process_item("Header Detection", status="error", error=err)
                    raise err
                header_row, column_mapping = smart_result
                if parser_mode != "summary" and 'col_pallet_count' not in column_mapping:
                    err = DataValidationError(
                        "Required column 'col_pallet_count' was not found in the worksheet headers. "
                        "Please add a pallet count column (e.g. 'PALLET', '拖数', '件数', '托数') to the source Excel. "
                        "This column is required for correct distribution of net weight, gross weight, and CBM values."
                    )
                    monitor.log_process_item("Header Validation", status="error", error=err)
                    raise err
                additional_header_rows = sheet_parser.find_all_header_rows(
                    sheet=sheet,
                    search_pattern=cfg.HEADER_IDENTIFICATION_PATTERN,
                    row_range=(header_row + 1, sheet.max_row),
                    col_range=(cfg.HEADER_SEARCH_COL_RANGE[0], cfg.HEADER_SEARCH_COL_RANGE[1]),
                    parser_mode=parser_mode
                )
                all_header_rows = [header_row] + additional_header_rows
                monitor.update_logs("tables_found", len(all_header_rows))
                all_tables_data = sheet_parser.extract_multiple_tables(sheet, all_header_rows, column_mapping, parser_mode=parser_mode)

            # Removed raw_tables_snapshot to avoid deepcopy overhead. Raw values are now saved in-place.
            # --- 5. Process Each Table (Instrumented) ---
            logging.debug(f"--- Starting Data Processing Loop for {len(all_tables_data)} Extracted Table(s) ---")
            
            for table_index, current_table_data in enumerate(all_tables_data):
                table_id_str = f"Table {table_index + 1}"
                
                # Check for empty/invalid data
                if not current_table_data:
                     monitor.log_warning(f"{table_id_str} is empty or invalid. Skipping.")
                     processed_tables.append([])
                     continue

                # --- 5.0.5: Normalize column types to Decimal/int ---
                data_processor.normalize_table_types(current_table_data)

                # 5a. CBM
                data_after_cbm = data_processor.process_cbm_column(current_table_data)
                data_normalized = data_after_cbm

                # --- 5.1: Validate Presence of Essential Data ---
                validate_data(data_normalized, table_id_str, column_mapping, monitor=monitor, phase='presence', parser_mode=parser_mode)
                
                try:
                    # 5b. Distribute
                    if parser_mode == "summary":
                        processed_tables.append(data_normalized)
                        data_for_aggregation = data_normalized
                    else:
                        # 5b.1 Strict Validation: Gross Weight MUST NOT be smaller than Net Weight (Before Distribution)
                        # This throws a DataValidationError if any single cell is inconsistent in the source data.
                        validate_data(data_normalized, table_id_str, column_mapping, monitor=monitor, phase='integrity', ignore_tare_warning=ignore_tare_warning, parser_mode=parser_mode)

                        data_after_distribution = data_processor.distribute_values(data_normalized, cfg.COLUMNS_TO_DISTRIBUTE, cfg.DISTRIBUTION_BASIS_COLUMN)
                        
                        # Validate distributed CBM and PCS proportions
                        validate_data(
                            data_after_distribution,
                            table_id_str,
                            column_mapping,
                            monitor=monitor,
                            phase='cbm_proportion',
                            ignore_cbm_warning=ignore_cbm_warning,
                            parser_mode=parser_mode
                        )
                        
                        processed_tables.append(data_after_distribution)
                        data_for_aggregation = data_after_distribution
                    
                    monitor.log_process_item(table_id_str, status="success")
                except Exception as table_e:
                    # Log failure for this specific table and fail fast (do not swallow or export partial invoice)
                    monitor.log_process_item(table_id_str, status="error", error=table_e)
                    raise

        except Exception as e:
            # Catch-all for the main Loading/Parsing/Extraction block
            monitor.log_process_item("Data Parsing/Extraction", status="error", error=e)
            raise # Re-raise to trigger outer exit codes if needed, though monitor captures it



        # --- 7. Output / Further Steps ---
        logging.debug(f"Final processed data structure contains {len(processed_tables)} table(s).")
        logging.debug(f"Primary aggregation mode used for DAF Compounding: {aggregation_mode_used.upper()}")




        # Resolve customer decimal rounding configuration
        customer_decimals = cfg.resolve_customer_decimals(input_filename)

        # --- 8. Export Results to JSON ---
        input_stem = Path(input_filename).stem
        client_prefix = input_stem.split('_')[0] if '_' in input_stem else (input_stem.split('-')[0] if '-' in input_stem else "")
        output_json_path, doc = export_invoice_data(
            output_dir=output_dir,
            input_filename=input_filename,
            input_stem=input_stem,
            actual_sheet_name=actual_sheet_name,
            aggregation_mode_used=aggregation_mode_used,
            processed_tables=processed_tables,
            warnings=monitor.warnings,
            customer_decimals=customer_decimals,
            client_prefix=client_prefix,
            return_document=True,
        )

        logging.debug(f"📁 Processed file: {input_filename}")

        # --- Profiler Report (non-invasive) ---
        loop_profiler.report(title=f"Sheet Parser Profiler — {input_filename}")
        loop_profiler.reset()
        
        return ParseResult(output_json_path, input_stem, doc)