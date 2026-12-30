"""Loopback-only playground with named fixtures. Never mount on the public site."""

from fastapi import FastAPI
from fastapi.responses import RedirectResponse
from starlette.middleware.trustedhost import TrustedHostMiddleware

from .store import FORMATS, Actor, Store, check
from .web import mount

actors = {
    "owner": Actor("owner", "林舟", "owner"),
    "edit": Actor("edit", "陈悦", "edit"),
    "view": Actor("view", "周宁", "view"),
}


def create(path=".data/demo.sqlite"):
    app = FastAPI()
    app.add_middleware(
        TrustedHostMiddleware, allowed_hosts=["127.0.0.1", "localhost", "testserver"]
    )
    store = Store(path)
    for fmt in FORMATS:
        with store.db() as db:
            found = db.execute(
                "SELECT id FROM office_docs WHERE id=?", (fmt,)
            ).fetchone()
        if not found:
            store.create("demo", fmt, actors["owner"], fmt)

    def identity(ws):
        def auth(db, team):
            actor = actors.get(ws.query_params.get("as", "owner"))
            check(actor and team == "demo", "无权限")
            return actor

        return auth

    def allowed(ws):
        return ws.client.host in ("127.0.0.1", "::1", "testclient") and ws.headers.get(
            "origin"
        ) == "http://" + ws.headers.get("host", "")

    mount(app, store, identity, allowed)

    @app.get("/")
    def root():
        return RedirectResponse("/office/docx")

    return app
