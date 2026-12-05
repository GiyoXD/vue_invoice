import logging
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, List, Optional, Tuple

from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import coordinate_to_tuple, get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.worksheet.worksheet import Worksheet

from core.system_config import sys_config

logger = logging.getLogger(__name__)

DEFAULT_ROW_HEIGHT_PT: float = 15.0
DEFAULT_COL_WIDTH_CHARS: float = 8.43
STAMP_ANCHOR_PATTERN: re.Pattern[str] = re.compile(r"\bZENG\s+XUELI\b", re.IGNORECASE)


@dataclass(frozen=True)
class StampAnchor:
    cell: str
    col_offset_px: int = 0
    row_offset_px: int = 0


def _row_height_px(worksheet: Worksheet, row_idx: int) -> float:
    dim = worksheet.row_dimensions.get(row_idx)
    height_pt = dim.height if (dim is not None and dim.height is not None) else DEFAULT_ROW_HEIGHT_PT
    return float(height_pt) * (96.0 / 72.0)


def _col_width_px(worksheet: Worksheet, col_idx: int) -> float:
    col_letter = get_column_letter(col_idx)
    dim = worksheet.column_dimensions.get(col_letter)
    width_chars = dim.width if (dim is not None and dim.width is not None) else DEFAULT_COL_WIDTH_CHARS
    return float(width_chars) * 7.0 + 5.0


def _target_horizontal_span(worksheet: Worksheet, row_idx: int, col_idx: int) -> Tuple[int, float]:
    for rng in worksheet.merged_cells.ranges:
        if rng.min_row <= row_idx <= rng.max_row and rng.min_col <= col_idx <= rng.max_col:
            span_width = sum(_col_width_px(worksheet, c) for c in range(rng.min_col, rng.max_col + 1))
            return rng.min_col, span_width
    return col_idx, _col_width_px(worksheet, col_idx)


def find_stamp_anchor(
    worksheet: Worksheet,
    stamp_width: int,
    stamp_height: int,
    pattern: re.Pattern[str] = STAMP_ANCHOR_PATTERN,
) -> Optional[StampAnchor]:
    """Locate the first cell matching pattern and return a StampAnchor placing the stamp
    horizontally centered over that cell (or its merge span) with its bottom at the cell's top edge."""
    for row in worksheet.iter_rows():
        for cell in row:
            if not (isinstance(cell.value, str) and pattern.search(cell.value)):
                continue

            remaining_y = float(stamp_height)
            anchor_row = 1
            row_off_px = 0
            for r in range(cell.row - 1, 0, -1):
                row_h = _row_height_px(worksheet, r)
                if row_h >= remaining_y:
                    anchor_row = r
                    row_off_px = max(0, int(round(row_h - remaining_y)))
                    break
                remaining_y -= row_h

            span_start_col, span_width_px = _target_horizontal_span(worksheet, cell.row, cell.column)
            dx = (span_width_px - float(stamp_width)) / 2.0
            if dx >= 0:
                anchor_col = span_start_col
                col_off_px = int(round(dx))
                while True:
                    col_w = _col_width_px(worksheet, anchor_col)
                    if col_off_px < col_w:
                        break
                    col_off_px -= int(round(col_w))
                    anchor_col += 1
            else:
                remaining_x = -dx
                anchor_col = 1
                col_off_px = 0
                for c in range(span_start_col - 1, 0, -1):
                    col_w = _col_width_px(worksheet, c)
                    if col_w >= remaining_x:
                        anchor_col = c
                        col_off_px = max(0, int(round(col_w - remaining_x)))
                        break
                    remaining_x -= col_w

            return StampAnchor(
                cell=f"{get_column_letter(anchor_col)}{anchor_row}",
                col_offset_px=col_off_px,
                row_offset_px=row_off_px,
            )
    return None


class ImageInjector:
    """
    Handles low-level OpenPyXL image anchoring, stamp/signature placement, and pixel offset calculations.
    """

    def __init__(
        self,
        worksheet: Worksheet,
        pre_loaded_images: Optional[List[Any]] = None,
    ):
        self.worksheet = worksheet
        self.pre_loaded_images = pre_loaded_images or []

    def inject_image(self, image_path: str, cell_address: str = "N1") -> bool:
        """Injects an image directly at the specified cell address."""
        path = Path(image_path)
        if not path.is_file():
            logger.warning(f"Image path does not exist: {image_path}")
            return False
        img = Image(str(path))
        self.worksheet.add_image(img, cell_address)
        logger.debug(f"Injected image '{image_path}' at {cell_address}")
        return True

    def inject_image_with_offset(
        self,
        image_path: str,
        cell_address: str,
        col_offset_px: int = 0,
        row_offset_px: int = 0,
    ) -> bool:
        """Injects an image anchored at cell_address with explicit pixel offsets."""
        path = Path(image_path)
        if not path.is_file():
            logger.warning(f"Image path does not exist: {image_path}")
            return False
        row_idx, col_idx = coordinate_to_tuple(cell_address)

        img = Image(str(path))
        col_off_emu = pixels_to_EMU(col_offset_px)
        row_off_emu = pixels_to_EMU(row_offset_px)
        w_px = img.width or 100
        h_px = img.height or 100
        img_w_emu = pixels_to_EMU(w_px)
        img_h_emu = pixels_to_EMU(h_px)

        col_marker = max(0, col_idx - 1)
        row_marker = max(0, row_idx - 1)
        marker = AnchorMarker(col=col_marker, colOff=col_off_emu, row=row_marker, rowOff=row_off_emu)
        size = XDRPositiveSize2D(img_w_emu, img_h_emu)
        img.anchor = OneCellAnchor(_from=marker, ext=size)
        self.worksheet.add_image(img)
        logger.debug(f"Injected image '{image_path}' with offset ({col_offset_px}px, {row_offset_px}px) at {cell_address}")
        return True

    def inject_images(
        self,
        anchor_cell: str,
        signature_cell: Optional[str] = None,
        anchor_pattern: Optional[re.Pattern[str]] = None,
    ) -> None:
        """Injects default stamp, signature, and pre-loaded images into the sheet."""
        stamp_address = anchor_cell
        base_col_off_px = 0
        base_row_off_px = 0

        stamp_path = sys_config.template_image_dir / "stamp.png"
        sig_path = sys_config.template_image_dir / "signiture.png"
        if not sig_path.exists():
            sig_path = sys_config.template_image_dir / "signature.png"

        stamp_width = 120
        stamp_height = 120
        if stamp_path.is_file():
            stamp_img = Image(str(stamp_path))
            stamp_width = stamp_img.width or 120
            stamp_height = stamp_img.height or 120

        if anchor_pattern is not None:
            resolved = find_stamp_anchor(
                self.worksheet,
                stamp_width=stamp_width,
                stamp_height=stamp_height,
                pattern=anchor_pattern,
            )
            if resolved is not None:
                stamp_address = resolved.cell
                base_col_off_px = resolved.col_offset_px
                base_row_off_px = resolved.row_offset_px

        if base_col_off_px or base_row_off_px:
            self.inject_image_with_offset(
                str(stamp_path),
                stamp_address,
                col_offset_px=base_col_off_px,
                row_offset_px=base_row_off_px,
            )
        else:
            self.inject_image(str(stamp_path), stamp_address)

        if signature_cell is not None:
            self.inject_image(str(sig_path), signature_cell)
        else:
            col_off_px = base_col_off_px + int(stamp_width * 0.35)
            row_off_px = base_row_off_px + int(stamp_height * 0.25)
            self.inject_image_with_offset(str(sig_path), stamp_address, col_offset_px=col_off_px, row_offset_px=row_off_px)

        if self.pre_loaded_images:
            sheet_title = getattr(self.worksheet, "title", "Sheet")
            logger.info(f"Injecting {len(self.pre_loaded_images)} pre-loaded images into sheet '{sheet_title}'")
            for idx, img_item in enumerate(self.pre_loaded_images):
                inc_offset = idx * 10
                if isinstance(img_item, (str, Path)):
                    self.inject_image_with_offset(str(img_item), stamp_address, col_offset_px=inc_offset, row_offset_px=inc_offset)
                elif isinstance(img_item, Image):
                    row_idx, col_idx = coordinate_to_tuple(stamp_address)
                    col_off_emu = pixels_to_EMU(inc_offset)
                    row_off_emu = pixels_to_EMU(inc_offset)
                    w_px = img_item.width or 100
                    h_px = img_item.height or 100
                    img_w_emu = pixels_to_EMU(w_px)
                    img_h_emu = pixels_to_EMU(h_px)
                    marker = AnchorMarker(col=max(0, col_idx - 1), colOff=col_off_emu, row=max(0, row_idx - 1), rowOff=row_off_emu)
                    size = XDRPositiveSize2D(img_w_emu, img_h_emu)
                    img_item.anchor = OneCellAnchor(_from=marker, ext=size)
                    self.worksheet.add_image(img_item)
                else:
                    self.worksheet.add_image(img_item, stamp_address)
                logger.debug(f"Injected pre-loaded image at {stamp_address}")
