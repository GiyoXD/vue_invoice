import json
import logging
import os
from pathlib import Path
from typing import Dict, Any, List

# Define Project Root (Assuming this file is in core/system_config.py)
PROJECT_ROOT = Path(__file__).resolve().parent.parent

logger = logging.getLogger(__name__)


class ConfigurationError(Exception):
    """Raised when required configuration is missing or invalid."""
    pass


class SystemConfig:
    _instance = None
    
    # Required environment variables - app will fail loudly if these are missing
    REQUIRED_ENV_VARS: List[str] = [
        "BLUEPRINTS_ROOT",
        "BUNDLED_DIR",
    ]

    def __new__(cls):
        if cls._instance is None:
            cls._instance = super(SystemConfig, cls).__new__(cls)
            cls._instance._load_env_file()  # Load .env variables
            cls._instance._validate_required_vars()  # Fail fast if missing
        return cls._instance

    def _load_env_file(self):
        """Manually load .env file into os.environ if not already set."""
        env_path = PROJECT_ROOT / ".env"
        if env_path.exists():
            try:
                with open(env_path, "r", encoding="utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if not line or line.startswith("#"):
                            continue
                        if "=" in line:
                            key, value = line.split("=", 1)
                            key = key.strip()
                            value = value.strip().strip("'").strip('"')
                            # Only set if not already in environment (OS env var takes precedence)
                            if key and key not in os.environ:
                                os.environ[key] = value
                logger.info("Loaded .env file for environment configuration.")
            except Exception as e:
                logger.warning(f"Failed to parse .env file: {e}")

    def _validate_required_vars(self):
        """
        Validates that all required environment variables are set.
        Raises ConfigurationError if any are missing - no silent fallbacks.
        """
        missing = []
        for var in self.REQUIRED_ENV_VARS:
            if not os.getenv(var):
                missing.append(var)
        
        if missing:
            raise ConfigurationError(
                f"Missing required environment variables: {', '.join(missing)}. "
                f"Please ensure your .env file contains: {', '.join(self.REQUIRED_ENV_VARS)}"
            )
        logger.info(f"Configuration validated: all {len(self.REQUIRED_ENV_VARS)} required env vars present.")

    @property
    def base_dir(self) -> Path:
        return PROJECT_ROOT

    @property
    def blueprints_root(self) -> Path:
        return self._resolve_path("blueprints_root", "storage/blueprints", env_key="BLUEPRINTS_ROOT")

    @property
    def bundled_dir(self) -> Path:
        """
        The bundled directory contains customer folders with config + template co-located.
        Structure: bundled/{CustomerCode}/{CustomerCode}_config.json + {CustomerCode}.xlsx
        """
        return self._resolve_path("bundled", "storage/blueprints/bundled", env_key="BUNDLED_DIR")

    @property
    def templates_dir(self) -> Path:
        """For backward compatibility - points to bundled_dir since templates are now co-located."""
        return self.bundled_dir

    @property
    def registry_dir(self) -> Path:
        """For backward compatibility - points to bundled_dir since configs are now co-located."""
        return self.bundled_dir

    def _default_local_app_data_dir(self) -> Path:
        """Resolve the per-user application data directory."""
        local_app_data = os.getenv("LOCALAPPDATA")
        if local_app_data:
            return Path(local_app_data) / "VueInvoiceManager"
        xdg_data_home = os.getenv("XDG_DATA_HOME")
        if xdg_data_home:
            return Path(xdg_data_home) / "VueInvoiceManager"
        return Path.home() / ".local" / "share" / "VueInvoiceManager"

    def _resolve_app_data_path(self, env_key: str, relative_subpath: str) -> Path:
        """Resolve a runtime data path from env var, defaulting under Local AppData."""
        env_val = os.getenv(env_key)
        if env_val:
            path_obj = Path(env_val)
            if path_obj.is_absolute():
                return path_obj.resolve()
            return (PROJECT_ROOT / path_obj).resolve()
        return (self._default_local_app_data_dir() / relative_subpath).resolve()

    @property
    def assets_dir(self) -> Path:
        """Read-only application assets tracked in the repository."""
        return (PROJECT_ROOT / "assets").resolve()

    @property
    def master_config_path(self) -> Path:
        """Read-only master_config.json asset containing default blueprint layout rules."""
        return self.assets_dir / "master_config.json"

    @property
    def sqlite_db_path(self) -> Path:
        """SQLite database file path; defaults to Local AppData."""
        return self._resolve_app_data_path("SQLITE_DB_PATH", "storage/db/invoice_registry.db")

    @property
    def output_dir(self) -> Path:
        """Directory for generated invoice files; defaults to Local AppData."""
        return self._resolve_app_data_path("OUTPUT_DIR", "storage/generated")

    @property
    def temp_uploads_dir(self) -> Path:
        """Base directory for temporary uploads; defaults to Local AppData."""
        return self._resolve_app_data_path("TEMP_UPLOADS_DIR", "temp_uploads")

    @property
    def invoice_uploads_dir(self) -> Path:
        """Temporary upload directory for invoice generator source Excel files."""
        return self.temp_uploads_dir / "invoice"

    @property
    def blueprint_uploads_dir(self) -> Path:
        """Temporary upload directory for blueprint scanner/template Excel files."""
        return self.temp_uploads_dir / "blueprint"

    @property
    def processed_dir(self) -> Path:
        """Permanent directory for processed invoice JSON files awaiting review; defaults to Local AppData."""
        return self._resolve_app_data_path("PROCESSED_DIR", "storage/processed")

    @property
    def run_log_dir(self) -> Path:
        """Directory for pipeline run logs; defaults to Local AppData."""
        return self._resolve_app_data_path("RUN_LOG_DIR", "run_log")

    @property
    def frontend_dir(self) -> Path:
        return self._resolve_path("frontend", "frontend", env_key="FRONTEND_DIR")

    @property
    def template_image_dir(self) -> Path:
        """Directory containing images to be injected into every generated template sheet."""
        return self._resolve_path("template_image_dir", "assets/images", env_key="TEMPLATE_IMAGE_DIR")

    @property
    def api_port(self) -> int:
        env_val = os.getenv("API_PORT")
        if env_val and env_val.isdigit():
            return int(env_val)
        return 8080

    @property
    def default_template_name(self) -> str:
        env_val = os.getenv("FALLBACK_TEMPLATE")
        if env_val:
            return env_val
        return "JF.xlsx"

    def _resolve_path(self, key: str, default_relative: str, env_key: str = None, required: bool = False) -> Path:
        """
        Resolves a path from environment variable or falls back to default.
        
        Args:
            key: Internal key name for logging
            default_relative: Fallback path relative to PROJECT_ROOT
            env_key: Environment variable name to check
            required: If True, raises ConfigurationError when env var is missing
        
        Returns:
            Resolved absolute Path
        
        Raises:
            ConfigurationError: If required=True and env var is not set
        """
        check_env = env_key if env_key else key.upper()
        env_val = os.getenv(check_env)
        
        if env_val:
            # Env paths are usually absolute, but if relative, assume from PROJECT_ROOT
            path_obj = Path(env_val)
            if path_obj.is_absolute():
                return path_obj.resolve()
            return (PROJECT_ROOT / path_obj).resolve()

        # If required and missing, fail loudly
        if required:
            raise ConfigurationError(
                f"Required configuration '{check_env}' is not set. "
                f"Please add it to your .env file."
            )

        # Use Fallback Default (only for optional paths)
        logger.debug(f"Using fallback for '{key}': {default_relative}")
        return (PROJECT_ROOT / default_relative).resolve()

# Singleton instance
sys_config = SystemConfig()
