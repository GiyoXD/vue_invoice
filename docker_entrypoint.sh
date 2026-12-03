#!/bin/bash
set -e

# Ensure runtime storage directories exist in mounted AppData volumes
mkdir -p /app/storage/db /app/storage/processed /app/run_log /app/temp_uploads

# Execute the main command (uvicorn)
exec "$@"
