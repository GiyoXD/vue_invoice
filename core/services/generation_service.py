import json
import logging
import os
import tempfile
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any, Optional

from core.data_parser.data_processor import build_aggregations, calculate_all_footers
from core.data_parser.util.json_serializer import JsonSerializer
from core.invoice_generator.loaders import BlueprintLoader
from core.invoice_generator.models.request import GenerationOptions
from core.models import Aggregations, InvoiceDocument, InvoiceInfo
from core.orchestrator import Orchestrator
from core.services.adjustment_service import AdjustmentService
from core.system_config import sys_config

logger = logging.getLogger(__name__)


class GenerationError(Exception):
    """Base exception for invoice generation service errors."""


class InvalidGenerationInputError(GenerationError):
    """Raised when input paths, identifier, or target selection are invalid."""


class ProcessedJsonNotFoundError(GenerationError):
    """Raised when a validated processed JSON path does not exist."""


class CorruptJsonDataError(GenerationError):
    """Raised when a processed JSON file cannot be parsed as valid JSON."""

    def __init__(self, filename: str, parse_error: str) -> None:
        self.filename = filename
        self.parse_error = parse_error
        super().__init__(
            "The processed data file is corrupt or incomplete (truncated JSON). "
            "Please re-upload the source Excel file."
        )


class NoFilesGeneratedError(GenerationError):
    """Raised when generation completes with neither output files nor task errors."""


class GenerationBatchError(GenerationError):
    """Raised when all invoice generation tasks fail with errors."""

    def __init__(self, error_message: str, details: list[str], is_config_error: bool) -> None:
        self.error_message = error_message
        self.details = details
        self.is_config_error = is_config_error
        super().__init__(error_message)


@dataclass(frozen=True)
class GenerationTarget:
    loc: str
    mode: str


@dataclass(frozen=True)
class GenerationCommand:
    identifier: str
    json_path: str
    invoice_no: str
    invoice_date: str
    invoice_ref: str = ""
    generate_standard: bool = True
    generate_custom: bool = False
    generate_daf: bool = False
    generate_kh: bool = False
    generate_vn: bool = False
    generate_item_merged: bool = False
    targets: Optional[tuple[GenerationTarget, ...]] = None
    price_adjustment: Optional[list[list[Any]]] = None
    global_unit_price: Optional[Decimal] = None
    pricing_net_weight: bool = False
    auto_fit: bool = True
    split_sheets: bool = False


@dataclass(frozen=True)
class ModeSpec:
    key: str
    suffix: str
    name: str
    daf_mode: bool = False
    custom_mode: bool = False
    item_merged_mode: bool = False


MODE_SPECS: dict[str, ModeSpec] = {
    "Standard": ModeSpec(
        key="Standard",
        suffix="",
        name="Standard Invoice",
    ),
    "Custom": ModeSpec(
        key="Custom",
        suffix="_Custom",
        name="Custom Invoice",
        custom_mode=True,
    ),
    "DAF": ModeSpec(
        key="DAF",
        suffix="_DAF",
        name="DAF Invoice",
        daf_mode=True,
    ),
    "Item_Merged": ModeSpec(
        key="Item_Merged",
        suffix="_ItemMerged",
        name="Item-Merged Invoice",
        item_merged_mode=True,
    ),
}


@dataclass(frozen=True)
class BlueprintVariant:
    suffix: str
    config_path: Optional[Path] = None
    template_path: Optional[Path] = None
    config_data: Optional[dict[str, Any]] = None
    template_json_data: Optional[dict[str, Any]] = None
    template_xlsx_bytes: Optional[bytes] = None

    @classmethod
    def from_loader_dict(cls, raw: dict[str, Any]) -> "BlueprintVariant":
        raw_config_path = raw.get("config_path")
        raw_template_path = raw.get("template_path")
        return cls(
            suffix=str(raw["suffix"]),
            config_path=Path(raw_config_path) if raw_config_path else None,
            template_path=Path(raw_template_path) if raw_template_path else None,
            config_data=raw.get("config_data"),
            template_json_data=raw.get("template_json_data"),
            template_xlsx_bytes=raw.get("template_xlsx_bytes"),
        )


DEFAULT_VARIANT = BlueprintVariant(suffix="")


@dataclass(frozen=True)
class GenerationTask:
    variant: BlueprintVariant
    mode: ModeSpec


@dataclass(frozen=True)
class GenerationResult:
    output_paths: list[str]
    files: list[dict[str, Any]]
    errors: list[str]
    metadata: dict[str, Any]


def validate_identifier(identifier: str) -> str:
    """Validate that an invoice identifier is a safe single filename component."""
    cleaned = identifier.strip()
    if (
        not cleaned
        or "\x00" in cleaned
        or ".." in cleaned
        or "/" in cleaned
        or "\\" in cleaned
        or ":" in cleaned
        or Path(cleaned).name != cleaned
    ):
        raise InvalidGenerationInputError("Invalid identifier.")
    return cleaned


def resolve_processed_json_path(raw_path: str, processed_dir: Path) -> Path:
    """Resolve and confine raw_path to a .json file strictly inside processed_dir."""
    cleaned = raw_path.strip()
    if not cleaned or "\x00" in cleaned:
        raise InvalidGenerationInputError("Invalid json_path: path must not be empty.")

    try:
        processed_root = processed_dir.resolve()
        candidate = Path(cleaned).resolve()
    except (OSError, ValueError) as exc:
        raise InvalidGenerationInputError(f"Invalid json_path: {exc}") from exc

    if candidate == processed_root or not candidate.is_relative_to(processed_root):
        raise InvalidGenerationInputError(
            "Invalid json_path: path must be inside the processed directory."
        )

    if candidate.suffix.lower() != ".json":
        raise InvalidGenerationInputError(
            "Invalid json_path: only .json files are supported."
        )

    if not candidate.exists() or not candidate.is_file():
        raise ProcessedJsonNotFoundError("JSON file not found. Please upload again.")

    return candidate


class GenerationService:
    """Orchestrates loading processed invoice JSON, recalculating totals, and generating workbooks."""

    def __init__(self, orchestrator: Orchestrator, processed_dir: Optional[Path] = None) -> None:
        self._orchestrator = orchestrator
        self._processed_dir = processed_dir

    def generate(self, command: GenerationCommand) -> GenerationResult:
        identifier = validate_identifier(command.identifier)
        processed_dir = (
            self._processed_dir if self._processed_dir is not None else sys_config.processed_dir
        )
        json_path = resolve_processed_json_path(command.json_path, processed_dir)

        doc = self._load_document(json_path)
        tasks = self._resolve_tasks(json_path, command)
        if not tasks:
            raise InvalidGenerationInputError("No invoice type selected.")

        self._apply_overrides_and_recalculate(doc, command)

        full_data = doc.model_dump(by_alias=True, exclude_none=True)
        json_string = JsonSerializer.serialize_to_json(full_data, indent=4)
        self._save_document_atomic(json_path, json_string)

        output_paths, generated_files, errors = self._run_batch(
            json_path=json_path,
            doc=doc,
            identifier=identifier,
            tasks=tasks,
            auto_fit=command.auto_fit,
            split_sheets=command.split_sheets,
        )

        if not generated_files:
            if not errors:
                raise NoFilesGeneratedError("No files generated")

            config_errors = [err for err in errors if "CRITICAL: No 'header_row'" in err]
            if config_errors:
                error_message = next(
                    (line.strip() for line in config_errors[0].splitlines() if "CRITICAL:" in line),
                    config_errors[0].splitlines()[0].strip(),
                )
                raise GenerationBatchError(error_message, details=errors, is_config_error=True)

            error_message = errors[0].splitlines()[0].strip()
            raise GenerationBatchError(error_message, details=errors, is_config_error=False)

        packaged_files = self._orchestrator.package_files(generated_files, identifier)
        serialized_metadata = json.loads(json_string)

        return GenerationResult(
            output_paths=output_paths,
            files=packaged_files,
            errors=errors,
            metadata=serialized_metadata,
        )

    @staticmethod
    def _load_document(json_path: Path) -> InvoiceDocument:
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                raw_data = json.load(f)
        except json.JSONDecodeError as exc:
            raise CorruptJsonDataError(json_path.name, str(exc)) from exc
        return InvoiceDocument.model_validate(raw_data)

    @staticmethod
    def _apply_overrides_and_recalculate(doc: InvoiceDocument, command: GenerationCommand) -> None:
        doc.invoice_info = InvoiceInfo(
            col_inv_no=command.invoice_no,
            col_inv_date=command.invoice_date,
            col_inv_ref=command.invoice_ref,
        )

        if command.pricing_net_weight or command.global_unit_price is not None:
            doc.metadata.pricing_net_weight = True
            if command.global_unit_price is not None:
                AdjustmentService.apply_net_weight_pricing(doc, command.global_unit_price)

        # Always rebuild fresh aggregations and footers from detail_rows to prevent adjustment stacking.
        pricing_column = "col_net" if doc.metadata.pricing_net_weight else "col_qty_sf"
        doc.aggregations = Aggregations.model_validate(
            build_aggregations(
                data=doc.detail_rows,
                decimals_map=doc.customer_decimals,
                chunk_size=doc.metadata.DAF_chunk_size,
                item_separator=doc.metadata.DAF_intra_separator,
                line_separator=doc.metadata.DAF_inter_separator,
                pricing_column=pricing_column,
            )
        )
        doc.footer_data = calculate_all_footers(
            processed_tables=doc.detail_tables,
            decimals_map=doc.customer_decimals,
            pricing_column=pricing_column,
        )
        doc.price_adjustment = []

        if command.price_adjustment:
            AdjustmentService.apply_price_adjustments(doc, command.price_adjustment)

    @staticmethod
    def _save_document_atomic(json_path: Path, json_string: str) -> None:
        temp_fd, temp_path = tempfile.mkstemp(
            suffix=".json.tmp", dir=str(json_path.parent)
        )
        try:
            with os.fdopen(temp_fd, "w", encoding="utf-8") as f:
                f.write(json_string)
                f.flush()
                os.fsync(f.fileno())
            os.replace(temp_path, str(json_path))
        except Exception:
            if os.path.exists(temp_path):
                os.unlink(temp_path)
            raise

    @staticmethod
    def _resolve_tasks(json_path: Path, command: GenerationCommand) -> list[GenerationTask]:
        loader = BlueprintLoader(
            base_config_dir=sys_config.registry_dir,
            base_template_dir=sys_config.templates_dir,
        )
        all_variants = loader.load_all_variants(str(json_path))
        variant_map = {
            variant.suffix: variant
            for variant in (BlueprintVariant.from_loader_dict(item) for item in all_variants)
        }

        if command.targets is not None:
            tasks: list[GenerationTask] = []
            for target in command.targets:
                if not target.loc or not target.mode or target.mode not in MODE_SPECS:
                    continue

                variant_suffix = f"_{target.loc}" if target.loc != "Default" else ""
                variant = variant_map.get(variant_suffix)
                if variant is None:
                    if target.loc == "Default":
                        variant = DEFAULT_VARIANT
                    else:
                        continue

                tasks.append(GenerationTask(variant=variant, mode=MODE_SPECS[target.mode]))
            return tasks

        flag_mode_pairs = (
            (command.generate_standard, MODE_SPECS["Standard"]),
            (command.generate_custom, MODE_SPECS["Custom"]),
            (command.generate_daf, MODE_SPECS["DAF"]),
            (command.generate_item_merged, MODE_SPECS["Item_Merged"]),
        )
        modes = [mode for enabled, mode in flag_mode_pairs if enabled]

        variants: list[BlueprintVariant] = []
        if command.generate_kh and "_KH" in variant_map:
            variants.append(variant_map["_KH"])
        if command.generate_vn and "_VN" in variant_map:
            variants.append(variant_map["_VN"])

        if not variants:
            variants = [variant_map["_KH"]] if "_KH" in variant_map else [DEFAULT_VARIANT]

        return [
            GenerationTask(variant=variant, mode=mode)
            for variant in variants
            for mode in modes
        ]

    def _run_batch(
        self,
        json_path: Path,
        doc: InvoiceDocument,
        identifier: str,
        tasks: list[GenerationTask],
        auto_fit: bool,
        split_sheets: bool,
    ) -> tuple[list[str], list[tuple[str, bytes]], list[str]]:
        template_dir = sys_config.bundled_dir
        config_dir = sys_config.bundled_dir

        output_paths: list[str] = []
        generated_files: list[tuple[str, bytes]] = []
        errors: list[str] = []

        with tempfile.TemporaryDirectory(prefix="invoice_gen_tmp_") as tmpdir:
            base_output_dir = Path(tmpdir)
            for task in tasks:
                variant_suffix = task.variant.suffix
                try:
                    filename = f"{identifier}_Invoice{variant_suffix}{task.mode.suffix}.xlsx"
                    output_path = base_output_dir / filename
                    gen_options = GenerationOptions(
                        daf_mode=task.mode.daf_mode,
                        custom_mode=task.mode.custom_mode,
                        item_merged_mode=task.mode.item_merged_mode,
                        enable_auto_fit=auto_fit,
                        split_sheets=split_sheets,
                        return_bytes=True,
                        explicit_config_data=task.variant.config_data,
                        explicit_template_json_data=task.variant.template_json_data,
                        explicit_template_xlsx_bytes=task.variant.template_xlsx_bytes,
                    )
                    result = self._orchestrator.generate_invoice(
                        json_path=json_path,
                        output_path=output_path,
                        template_dir=template_dir,
                        config_dir=config_dir,
                        explicit_config_path=task.variant.config_path,
                        explicit_template_path=task.variant.template_path,
                        input_data_dict=doc,
                        options=gen_options,
                    )
                    if result:
                        items = result if isinstance(result, list) else [result]
                        for fname, fbytes in items:
                            output_paths.append(fname)
                            generated_files.append((fname, fbytes))
                except Exception as exc:
                    prefix = variant_suffix.lstrip("_")
                    task_name = f"{prefix} {task.mode.name}" if prefix else task.mode.name
                    logger.error(f"Failed to generate {task_name}: {exc}", exc_info=True)
                    errors.append(f"Failed to generate {task_name}: {exc}")

        return output_paths, generated_files, errors
