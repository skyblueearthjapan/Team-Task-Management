"""FastAPI の入口。画面用 API（/api/*）、PC のアプリ用 API、/auth/*、/admin、/healthz。

起動時に設定を読み（欠けていれば起動しない）、安全装置を確かめる。
起動: `uvicorn --factory app.main:create_app`
"""
from __future__ import annotations

import logging

from fastapi import Depends, FastAPI, Request
from fastapi.exceptions import RequestValidationError
from fastapi.responses import JSONResponse, RedirectResponse, Response
from sqlalchemy import text
from sqlalchemy.orm import Session

from app import admin, api_agent, api_web, auth, google_delegate, safety
from app.config import get_settings
from app.db import get_db
from app.device_auth import ApiError

log = logging.getLogger(__name__)


def create_app() -> FastAPI:
    settings = get_settings()  # fail-closed: 必須の値が欠けていればここで止まる
    safety.verify_startup(settings)
    logging.basicConfig(level=logging.INFO)
    log.info("starting teamtask api (APP_ENV=%s)", settings.app_env)

    app = FastAPI(title="teamtask", docs_url=None, redoc_url=None, openapi_url=None)

    @app.exception_handler(ApiError)
    async def _api_error(request: Request, exc: ApiError) -> Response:
        return JSONResponse(exc.body, status_code=exc.status, headers={"Cache-Control": "no-store"})

    @app.exception_handler(RequestValidationError)
    async def _validation(request: Request, exc: RequestValidationError) -> Response:
        errors = [{"field": ".".join(str(p) for p in e.get("loc", [])[1:]) or "body",
                   "message": "入力の形が正しくありません。"} for e in exc.errors()]
        return JSONResponse({"errors": errors}, status_code=400)

    @app.exception_handler(auth.AuthRequired)
    async def _auth_required(request: Request, exc: auth.AuthRequired) -> Response:
        return RedirectResponse("/auth/login?next=" + request.url.path, status_code=302)

    @app.exception_handler(auth.AdminForbidden)
    async def _admin_forbidden(request: Request, exc: auth.AdminForbidden) -> Response:
        return auth.message_page("使えません", "管理画面は管理者だけが使えます。", 403, "/auth/login", "ログインし直す")

    @app.get("/healthz")
    def healthz(db: Session = Depends(get_db)) -> Response:
        # env は切り替えの確認（staging / production）に使う。秘密は出さない。
        try:
            db.execute(text("SELECT 1"))
        except Exception:  # noqa: BLE001
            log.exception("healthz: db check failed")
            return JSONResponse({"ok": False, "env": settings.app_env}, status_code=503)
        return JSONResponse({"ok": True, "env": settings.app_env})

    @app.middleware("http")
    async def _no_store(request: Request, call_next):
        response = await call_next(request)
        if request.url.path.startswith("/api/"):
            response.headers.setdefault("Cache-Control", "no-store")
        return response

    app.include_router(auth.router)
    app.include_router(google_delegate.router)
    app.include_router(api_agent.router)
    app.include_router(api_web.router)
    app.include_router(admin.router)
    return app
