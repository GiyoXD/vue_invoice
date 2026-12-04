import logging
import os
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from core.models import InvoiceDocument, InvoiceRow
from core.utils.loop_profiler import loop_profiler
from core.utils.pipeline_monitor import PipelineMonitor

from . import config as cfg
from . import data_processor
from . import sheet_parser
from .workbook_reader import ExcelWorkbookReader
from .raw_row import RawInvoiceRow
from .util.exporter import export_invoice_data
from .util.io_helper import prepare_input_source, resolve_output_dir, validate_and_resolve_filepath
from .validation import DataValidationError, validate_data

logger = logging.getLogger(__name__)


class ParseResult(tuple):
    def __new__(cls, output_json_path: Path, input_stem: str, document: Optional[InvoiceDocument] = None):
        return super().__new__(cls, (output_json_path, input_stem))

    def __init__(self, output_json_path: Path, input_stem: str, document: Optional[InvoiceDocument] = None):
        self.output_json_path = output_json_path
        self.input_stem = input_stem
        self.document = document


def _get_aggregation_mode(input_filename: str) -> str:
    """Determine aggregation mode ('custom' or 'standard') from workbook filename prefixes."""
    for prefix in cfg.CUSTOM_AGGREGATION_WORKBOOK_PREFIXES:
        if input_filename.startswith(prefix):
            logger.info(f"Using CUSTOM aggregation (Prefix: {prefix})")
            return "custom"
    return "standard"


def _load_and_extract_tables(
    input_filepath: Union[str, Any],
    parser_mode: str,
    monitor: PipelineMonitor,
) -> Tuple[str, Dict[str, str], List[List[RawInvoiceRow]]]:
    """Load the Excel worksheet, detect header rows, and extract all raw tables."""
    source_name = getattr(input_filepath, 'name', 'in-memory buffer') if hasattr(input_filepath, 'read') else str(input_filepath)
    logger.debug(f"Loading workbook: {source_name}")

    with ExcelWorkbookReader(input_filepath) as handler:
        active_sheet = handler.load_sheet(sheet_name=None, data_only=True)
        candidate_sheets = [active_sheet] + [
            ws for ws in handler.workbook.worksheets if ws is not active_sheet
        ]

        sheet = None
        smart_result = None
        for candidate in candidate_sheets:
            smart_result = sheet_parser.find_and_map_smart_headers(candidate, parser_mode=parser_mode)
            if smart_result:
                sheet = candidate
                break

        if not smart_result or sheet is None:
            checked = [ws.title for ws in candidate_sheets]
            err = RuntimeError(f"Smart header detection failed across sheets: {checked}")
            monitor.log_process_item("Header Detection", status="error", error=err)
            raise err

        actual_sheet_name = sheet.title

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
            row_range=(header_row + 1, sheet.max_row),
            parser_mode=parser_mode,
        )
        all_header_rows = [header_row] + additional_header_rows
        monitor.update_logs("tables_found", len(all_header_rows))
        all_tables_data = sheet_parser.extract_multiple_tables(
            sheet, all_header_rows, column_mapping, parser_mode=parser_mode
        )

    return actual_sheet_name, column_mapping, all_tables_data


def _process_table(
    current_table_data: List[RawInvoiceRow],
    table_id_str: str,
    column_mapping: Dict[str, str],
    customer_decimals: Dict[str, int],
    monitor: PipelineMonitor,
    parser_mode: str,
    ignore_tare_warning: bool,
    ignore_cbm_warning: bool,
) -> List[InvoiceRow]:
    """Process, validate, and normalize a single extracted table into InvoiceRow items."""
    if not current_table_data:
        monitor.log_warning(f"{table_id_str} is empty or invalid. Skipping.")
        return []

    data_after_cbm = data_processor.process_cbm_column(current_table_data)
    data_normalized = data_processor.normalize_table_types(data_after_cbm, decimals_map=customer_decimals)
    validate_data(data_normalized, table_id_str, column_mapping, monitor=monitor, phase='presence', parser_mode=parser_mode)

    try:
        if parser_mode == "summary":
            result_rows = [r.to_invoice_row() for r in data_normalized]
        else:
            deferred_errors: List[DataValidationError] = []
            try:
                validate_data(
                    data_normalized,
                    table_id_str,
                    column_mapping,
                    monitor=monitor,
                    phase='integrity',
                    ignore_tare_warning=ignore_tare_warning,
                    parser_mode=parser_mode,
                )
            except DataValidationError as ve:
                if not ve.bypassable_kinds:
                    raise
                deferred_errors.append(ve)

            data_after_distribution = data_processor.distribute_values(
                data_normalized,
                cfg.COLUMNS_TO_DISTRIBUTE,
                cfg.DISTRIBUTION_BASIS_COLUMN,
                decimals_map=customer_decimals,
            )

            try:
                validate_data(
                    data_after_distribution,
                    table_id_str,
                    column_mapping,
                    monitor=monitor,
                    phase='cbm_proportion',
                    ignore_cbm_warning=ignore_cbm_warning,
                    parser_mode=parser_mode,
                )
            except DataValidationError as ve:
                if not ve.bypassable_kinds:
                    raise
                deferred_errors.append(ve)

            if deferred_errors:
                raise DataValidationError.combine(deferred_errors)

            result_rows = [r.to_invoice_row() for r in data_after_distribution]

        monitor.log_process_item(table_id_str, status="success")
        return result_rows
    except Exception as table_e:
        monitor.log_process_item(table_id_str, status="error", error=table_e)
        raise


def run_data_parser(
    input_excel_override: Union[str, Any] = None,
    input_filename_override: str = None,
    output_dir_override: str = None,
    ignore_tare_warning: bool = False,
    ignore_cbm_warning: bool = False,
    parser_mode: str = "standard"
) -> ParseResult:
    """
    Main entry point for the invoice automation process.
    """
    output_dir = resolve_output_dir(output_dir_override)
    input_filepath, input_name, is_buffer = prepare_input_source(
        input_excel_override, input_filename_override
    )
    monitor_output_path = output_dir / f"{Path(input_name).stem}_parser.json"

    with PipelineMonitor(monitor_output_path, step_name="Data Parser") as monitor:
        logger.debug("--- Starting Invoice Automation ---")
        monitor.update_logs("input_file", input_name)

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

        logger.info(f"Processing workbook: {input_filename}")
        customer_decimals = cfg.get_customer_decimals(input_filename)
        aggregation_mode_used = _get_aggregation_mode(input_filename)

        processed_tables: List[List[InvoiceRow]] = []
        try:
            actual_sheet_name, column_mapping, all_tables_data = _load_and_extract_tables(
                input_filepath, parser_mode, monitor
            )

            logger.debug(f"--- Starting Data Processing Loop for {len(all_tables_data)} Extracted Table(s) ---")
            deferred_table_errors: List[DataValidationError] = []
            for table_index, current_table_data in enumerate(all_tables_data):
                try:
                    processed_tables.append(
                        _process_table(
                            current_table_data=current_table_data,
                            table_id_str=f"Table {table_index + 1}",
                            column_mapping=column_mapping,
                            customer_decimals=customer_decimals,
                            monitor=monitor,
                            parser_mode=parser_mode,
                            ignore_tare_warning=ignore_tare_warning,
                            ignore_cbm_warning=ignore_cbm_warning,
                        )
                    )
                except DataValidationError as ve:
                    if not ve.bypassable_kinds:
                        raise
                    deferred_table_errors.append(ve)
            if deferred_table_errors:
                raise DataValidationError.combine(deferred_table_errors)
        except Exception as e:
            monitor.log_process_item("Data Parsing/Extraction", status="error", error=e)
            raise

        logger.debug(f"Final processed data structure contains {len(processed_tables)} table(s).")
        logger.debug(f"Primary aggregation mode used for DAF Compounding: {aggregation_mode_used.upper()}")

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

        logger.debug(f"📁 Processed file: {input_filename}")

        loop_profiler.report(title=f"Sheet Parser Profiler — {input_filename}")
        loop_profiler.reset()

        return ParseResult(output_json_path, input_stem, doc)
