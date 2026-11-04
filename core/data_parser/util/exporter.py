import datetime
import json
import logging
import os
import shutil
import tempfile
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple, Union, Sequence

from .serializer import Serializer
from .. import config as cfg
from ..data_processor import build_aggregations, calculate_all_footers, normalize_table_types
from core.models import Aggregations, DEFAULT_CUSTOMER_DECIMALS, InvoiceDocument, InvoiceMetadata, InvoiceRow

logger = logging.getLogger(__name__)


def export_invoice_data(
    output_dir: Path,
    input_filename: str,
    input_stem: str,
    actual_sheet_name: str,
    aggregation_mode_used: str,
    processed_tables: Sequence[Sequence[Union[InvoiceRow, Dict[str, Any]]]],
    warnings: List[str],
    customer_decimals: Optional[Dict[str, int]] = None,
    client_prefix: str = "",
    return_document: bool = False,
) -> Union[Path, Tuple[Path, InvoiceDocument]]:
    """
    Constructs the canonical InvoiceDocument model from the processed tables and metadata,
    serializes it using the custom Serializer utility, and atomically writes it to disk.

    Args:
        output_dir (Path): Directory where the output JSON file will be stored.
        input_filename (str): The name of the processed input Excel file.
        input_stem (str): The filename stem (no extension) of the input Excel file.
        actual_sheet_name (str): The title of the worksheet processed.
        aggregation_mode_used (str): The name of the aggregation mode used (standard/custom).
        processed_tables (Sequence[Sequence[Union[InvoiceRow, Dict[str, Any]]]]): Processed table rows.
        warnings (List[str]): Run-time processing warnings.
        customer_decimals (Optional[Dict[str, int]]): Custom decimal precision configuration.
        client_prefix (str): Prefix identifying the client.
        return_document (bool): Whether to return the constructed InvoiceDocument alongside the file path.

    Returns:
        Union[Path, Tuple[Path, InvoiceDocument]]: The output JSON path, or (output_json_path, doc).
    """
    # 1. Construct InvoiceMetadata and parse rows
    metadata = InvoiceMetadata(
        filename=input_filename,
        client_prefix=client_prefix,
        worksheet_name=actual_sheet_name,
        DAF_compounding_input_mode=aggregation_mode_used,
        DAF_chunk_size=cfg.DAF_CHUNK_SIZE,
        DAF_intra_separator=cfg.DAF_INTRA_CHUNK_SEPARATOR,
        DAF_inter_separator=cfg.DAF_INTER_CHUNK_SEPARATOR,
        timestamp=datetime.datetime.now().isoformat(),
        warnings=warnings,
    )

    parsed_tables: List[List[InvoiceRow]] = [
        [r if isinstance(r, InvoiceRow) else InvoiceRow.from_raw_dict(r) for r in table]
        for table in processed_tables
    ]

    decimals = {**DEFAULT_CUSTOMER_DECIMALS, **(customer_decimals or {})}
    for table in parsed_tables:
        normalize_table_types(table, decimals_map=decimals)
    detail_rows = [r for table in parsed_tables for r in table]

    # 2. Precompute aggregations and footers explicitly
    aggregations = build_aggregations(
        data=detail_rows,
        decimals_map=decimals,
        chunk_size=cfg.DAF_CHUNK_SIZE,
        item_separator=cfg.DAF_INTRA_CHUNK_SEPARATOR,
        line_separator=cfg.DAF_INTER_CHUNK_SEPARATOR,
    )
    footer_data = calculate_all_footers(
        processed_tables=parsed_tables,
        decimals_map=decimals,
    )

    doc = InvoiceDocument(
        metadata=metadata,
        detail_tables=parsed_tables,
        aggregations=Aggregations.model_validate(aggregations),
        footer_data=footer_data,
        price_adjustment=[],
        customer_decimals=decimals,
    )

    final_json_structure = doc.model_dump(by_alias=True, exclude_none=True)

    # 3. Serialize payload using Serializer helper
    try:
        json_output_string = Serializer.serialize_to_json(final_json_structure, indent=4)
    except TypeError as json_err:
        logger.error(f"Failed to serialize data to JSON: {json_err}. Check data types.", exc_info=True)
        raise json_err
    except Exception as e:
        logger.error(f"An unexpected error occurred during JSON generation: {e}", exc_info=True)
        raise e

    logger.debug(f"Generated JSON output structure successfully ({len(json_output_string)} chars).")

    # 4. Determine target filename & path
    json_output_filename = f"{input_stem}.json"
    output_json_path = output_dir / json_output_filename
    logger.debug(f"Determined output JSON path: {output_json_path}")

    # 5. Atomic Write with post-write verification
    try:
        output_json_path.parent.mkdir(parents=True, exist_ok=True)
        temp_fd, temp_path = tempfile.mkstemp(
            suffix='.json.tmp', dir=str(output_json_path.parent)
        )
        try:
            with os.fdopen(temp_fd, 'w', encoding='utf-8') as f_json:
                f_json.write(json_output_string)
                f_json.flush()
                os.fsync(f_json.fileno())  # Guarantee persistence to media

            # Verify integrity of written output
            with open(temp_path, 'r', encoding='utf-8') as f_verify:
                json.load(f_verify)  # Raises JSONDecodeError if truncated or corrupted

            # Atomic swap
            shutil.move(temp_path, str(output_json_path))
            logger.info(f"Successfully saved JSON output to '{output_json_path}' (verified)")
        except Exception:
            if os.path.exists(temp_path):
                os.unlink(temp_path)
            raise
    except json.JSONDecodeError as verify_err:
        logger.error(f"CRITICAL: JSON integrity check failed after write — output would be truncated/corrupt: {verify_err}")
        raise RuntimeError(
            f"JSON output verification failed: the generated data could not be re-parsed. "
            f"Details: {verify_err}"
        )
    except IOError as io_err:
        logger.error(f"Failed to write JSON output to file '{output_json_path}': {io_err}")
        raise io_err
    except Exception as write_err:
        logger.error(f"An unexpected error occurred while writing JSON file: {write_err}", exc_info=True)
        raise write_err

    if return_document:
        return output_json_path, doc
    return output_json_path
