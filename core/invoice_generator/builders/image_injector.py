import logging
from pathlib import Path
from typing import Any, List, Optional

from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import coordinate_to_tuple
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.worksheet.worksheet import Worksheet

from core.system_config import sys_config

logger = logging.getLogger(__name__)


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

    def inject_images(self, anchor_cell: str, signature_cell: Optional[str] = None) -> None:
        """Injects default stamp, signature, and pre-loaded images into the sheet."""
        stamp_address = anchor_cell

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

        self.inject_image(str(stamp_path), stamp_address)

        if signature_cell is not None:
            self.inject_image(str(sig_path), signature_cell)
        else:
            col_off_px = int(stamp_width * 0.35)
            row_off_px = int(stamp_height * 0.25)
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
