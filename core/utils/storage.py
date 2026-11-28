import os
import shutil
import logging
import time
from pathlib import Path
from contextlib import contextmanager
from typing import Iterable, Optional, Union
from core.system_config import sys_config

logger = logging.getLogger(__name__)


class TempFileStorage:
    """Helper class to abstract file saving, deletion, and directory cleanup operations."""

    DEFAULT_RETENTION_SECONDS: int = 86400

    @staticmethod
    def get_temp_path(filename: str, prefix: str = "") -> Path:
        """Sanitize filename and return path in blueprint temp upload directory."""
        temp_dir = sys_config.blueprint_uploads_dir
        temp_dir.mkdir(parents=True, exist_ok=True)
        safe_name = Path(filename).name
        if prefix:
            return temp_dir / f"{prefix}_{safe_name}"
        return temp_dir / safe_name

    @staticmethod
    def save_file(file_stream, destination_path: Path) -> None:
        """Write file stream to destination path."""
        destination_path.parent.mkdir(parents=True, exist_ok=True)
        with open(destination_path, "wb") as buffer:
            shutil.copyfileobj(file_stream, buffer)

    @staticmethod
    def delete_file(file_path: Path) -> None:
        """Delete file safely if it is a file."""
        try:
            if file_path.is_file():
                file_path.unlink()
        except Exception as e:
            logger.warning(f"Failed to delete file {file_path}: {e}")

    @staticmethod
    def clear_directory(directory_path: Path) -> None:
        """Remove a directory and all its contents recursively."""
        try:
            if directory_path.is_dir():
                shutil.rmtree(directory_path)
        except Exception as e:
            logger.warning(f"Failed to clear directory {directory_path}: {e}")

    @staticmethod
    def cleanup_customer_templates(customer_code: str, locale: str) -> None:
        """Sanitize inputs and clean up customer template directory."""
        safe_customer = os.path.basename(customer_code)
        safe_locale = os.path.basename(locale)
        temp_dir = sys_config.blueprint_uploads_dir / "runtime_blueprints" / f"{safe_customer}_{safe_locale}"
        TempFileStorage.clear_directory(temp_dir)

    @staticmethod
    def clear_runtime_cache(customer_code: str, locale: str) -> None:
        """Clean up specific runtime cache path for a customer/locale variant."""
        TempFileStorage.cleanup_customer_templates(customer_code, locale)

    @staticmethod
    def cleanup_expired_files(
        directory: Path,
        max_age_seconds: int = DEFAULT_RETENTION_SECONDS,
        now: Optional[float] = None,
    ) -> int:
        """Delete files in directory whose mtime is at least max_age_seconds old."""
        if max_age_seconds < 0:
            raise ValueError("max_age_seconds must be non-negative")
        if not directory.exists() or not directory.is_dir():
            return 0

        current_time = time.time() if now is None else now
        deleted_count = 0
        subdirs: list[Path] = []

        for entry in directory.rglob("*"):
            if entry.is_dir():
                subdirs.append(entry)
                continue
            if not entry.is_file():
                continue
            try:
                if current_time - entry.stat().st_mtime >= max_age_seconds:
                    entry.unlink()
                    deleted_count += 1
            except OSError as e:
                logger.warning(f"Failed to delete expired temp file {entry}: {e}")

        for subdir in sorted(subdirs, key=lambda p: len(p.parts), reverse=True):
            try:
                subdir.rmdir()
            except OSError:
                # Expected when nested directory still contains non-expired files.
                pass

        return deleted_count

    @staticmethod
    def cleanup_temp_uploads(
        max_age_seconds: int = DEFAULT_RETENTION_SECONDS,
        now: Optional[float] = None,
    ) -> int:
        """Clean expired files from invoice and blueprint temp upload directories only."""
        deleted = 0
        for target_dir in (sys_config.invoice_uploads_dir, sys_config.blueprint_uploads_dir):
            deleted += TempFileStorage.cleanup_expired_files(
                target_dir,
                max_age_seconds=max_age_seconds,
                now=now,
            )
        if deleted:
            logger.info(f"Cleaned up {deleted} expired temp upload file(s).")
        return deleted


@contextmanager
def cleanup_on_failure(file_paths: Iterable[Union[str, Path]]):
    """Context manager to automatically delete temporary files if an exception occurs."""
    file_paths = list(file_paths)
    try:
        yield
    except Exception:
        for path in file_paths:
            TempFileStorage.delete_file(Path(path))
        raise


safe_temp_file_scope = cleanup_on_failure

