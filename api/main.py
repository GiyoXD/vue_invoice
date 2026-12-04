import asyncio
import contextlib
import logging
from contextlib import asynccontextmanager
from fastapi import FastAPI
from fastapi.responses import RedirectResponse
from fastapi.staticfiles import StaticFiles
from pathlib import Path
from starlette.responses import Response
from starlette.types import Scope

# 1. Initialize System Config & Logging FIRST
from core.system_config import sys_config
from core.logger_config import setup_logging
from core.database import db_manager
from core.utils.storage import TempFileStorage

setup_logging(log_dir=sys_config.run_log_dir)

logger = logging.getLogger(__name__)


async def _periodic_temp_cleanup(interval_seconds: int = 3600) -> None:
    """Periodically sweep expired files from invoice and blueprint temp upload dirs."""
    while True:
        await asyncio.sleep(interval_seconds)
        try:
            await asyncio.to_thread(TempFileStorage.cleanup_temp_uploads)
        except Exception as e:
            logger.warning(f"Periodic temp upload cleanup failed: {e}")


@asynccontextmanager
async def lifespan(app: FastAPI):
    sys_config.invoice_uploads_dir.mkdir(parents=True, exist_ok=True)
    sys_config.blueprint_uploads_dir.mkdir(parents=True, exist_ok=True)
    sys_config.processed_dir.mkdir(parents=True, exist_ok=True)
    TempFileStorage.cleanup_temp_uploads()
    db_manager.init_db()
    cleanup_task: asyncio.Task[None] = asyncio.create_task(_periodic_temp_cleanup())
    try:
        yield
    finally:
        cleanup_task.cancel()
        with contextlib.suppress(asyncio.CancelledError):
            await cleanup_task


# 2. Create FastAPI App
app = FastAPI(title="Giyo Invoice API", lifespan=lifespan)

# Fix Windows MIME type registry issues for Javascript modules
import mimetypes
mimetypes.add_type("application/javascript", ".js")
mimetypes.add_type("text/css", ".css")

class NoCacheStaticFiles(StaticFiles):
    async def get_response(self, path: str, scope: Scope) -> Response:
        response = await super().get_response(path, scope)
        response.headers["Cache-Control"] = "no-cache"
        return response


# Mount frontend
app.mount("/frontend", NoCacheStaticFiles(directory=str(sys_config.frontend_dir), html=True), name="frontend")

# 4. Include Modular Routers
from api.routers import blueprint, upload, generate, history, templates, logs, google_sheets

app.include_router(blueprint.router)
app.include_router(upload.router)
app.include_router(generate.router)
app.include_router(history.router)
app.include_router(templates.router)
app.include_router(logs.router)
app.include_router(google_sheets.router)

# 5. Base Routes
@app.get("/")
def redirect_to_frontend():
    return RedirectResponse(url="/frontend/")

@app.get("/api/health")
async def health_check():
    return {"status": "ok"}


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=sys_config.api_port)
