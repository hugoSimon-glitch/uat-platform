from __future__ import annotations

import os
import sys
from pathlib import Path

# Windows Embeddable Python (._pth) runs in isolated path mode and does not add
# the script directory to sys.path automatically. Ensure project root is on sys.path
# before importing local `backend` packages.
BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from backend.api import router as api_router
from backend.db import init_db

STATIC_DIR = BASE_DIR / "static"


def create_app() -> FastAPI:
    init_db()

    app = FastAPI(title="端到端 UAT 管理平台 — Phase 1 (Python)")

    @app.exception_handler(HTTPException)
    async def http_exception_handler(_request: Request, exc: HTTPException):
        # Match consistent {"error": "..."} JSON format across all API errors
        detail = exc.detail if isinstance(exc.detail, str) else str(exc.detail)
        return JSONResponse(status_code=exc.status_code, content={"error": detail})

    @app.exception_handler(Exception)
    async def unhandled_exception_handler(_request: Request, exc: Exception):
        return JSONResponse(status_code=500, content={"error": f"伺服器發生未預期錯誤：{exc}"})

    app.include_router(api_router)

    if STATIC_DIR.exists():
        app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

        @app.get("/")
        def serve_index():
            return FileResponse(str(STATIC_DIR / "index.html"))

    return app


app = create_app()


if __name__ == "__main__":
    import uvicorn

    host = os.environ.get("HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "3100"))
    print(f"端到端 UAT 管理平台 (Python FastAPI) 已啟動：http://{host}:{port}")
    uvicorn.run(app, host=host, port=port, reload=False)
