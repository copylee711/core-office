import asyncio
import json
import re
import time
from dataclasses import dataclass, field
from pathlib import Path

from fastapi import APIRouter, HTTPException, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import ValidationError

from .store import Actor, Command, Problem, Store, check, digest

DIST = Path(__file__).resolve().parents[1] / "dist"


@dataclass(eq=False)
class Peer:
    actor: Actor
    target: str = ""
    cursor: list[int] | None = None
    wake: asyncio.Event = field(default_factory=asyncio.Event)
    dirty: bool = False


def mount(app, store, identity, allow_origin):
    router = APIRouter()
    rooms = {}

    @router.get("/office/{doc}")
    def page(doc: str):
        return FileResponse(DIST / "index.html", headers={"Cache-Control": "no-store"})

    @router.websocket("/api/office/ws/{doc}")
    async def live(ws: WebSocket, doc: str):
        await ws.accept()
        if not allow_origin(ws):
            await ws.close(4403)
            return
        auth = identity(ws)
        try:
            initial = await asyncio.to_thread(store.read, doc, auth)
        except Problem:
            await ws.close(4403)
            return
        room = rooms.setdefault(doc, set())
        peer = Peer(Actor(**initial["actor"]))
        room.add(peer)

        def signal(dirty=False):
            for other in room:
                other.dirty |= dirty
                other.wake.set()

        def members():
            return [
                {
                    "id": p.actor.id,
                    "name": p.actor.name,
                    "target": p.target,
                    "cursor": p.cursor,
                    "role": p.actor.role,
                }
                for p in room
            ]

        def authorized(db, team):
            actor = auth(db, team)
            check(actor == peer.actor, "权限已变化")
            return actor

        def refresh():
            with store.db() as db:
                row = db.execute(
                    "SELECT team FROM office_docs WHERE id=?", (doc,)
                ).fetchone()
                check(row, "文档不可用")
                authorized(db, row[0])

        pending = None
        notify = None
        try:
            # A write could have committed between the initial read and joining.
            peer.dirty = True
            signal()
            await ws.send_json({"type": "sync", **initial, "members": members()})
            seq = initial["state"]["seq"]
            pending = asyncio.create_task(ws.receive_text())
            tick = time.monotonic()
            count = 0
            while True:
                notify = asyncio.create_task(peer.wake.wait())
                done, _ = await asyncio.wait(
                    [pending, notify], timeout=2, return_when=asyncio.FIRST_COMPLETED
                )
                if not notify.done():
                    notify.cancel()
                if not done or peer.wake.is_set():
                    peer.wake.clear()
                    if peer.dirty:
                        peer.dirty = False
                        data = await asyncio.to_thread(store.read, doc, authorized, seq)
                        seq = data["state"]["seq"]
                        await ws.send_json(
                            {"type": "sync", **data, "members": members()}
                        )
                    else:
                        await asyncio.to_thread(refresh)
                        if done:
                            await ws.send_json(
                                {"type": "presence", "members": members()}
                            )
                if pending not in done:
                    continue
                raw = pending.result()
                pending = asyncio.create_task(ws.receive_text())
                if time.monotonic() - tick >= 1:
                    count = 0
                    tick = time.monotonic()
                count += 1
                if len(raw) > 120000 or count > 60:
                    await ws.close(1008)
                    return
                msg = json.loads(raw)
                if not isinstance(msg, dict):
                    raise TypeError()
                if "before" in msg:
                    cursor = msg["before"]
                    if type(cursor) is not int or not 0 < cursor <= 2**53:
                        raise ValueError()
                    page = await asyncio.to_thread(
                        store.read, doc, authorized, 0, cursor
                    )
                    await ws.send_json({"type": "history", "events": page["events"]})
                    continue
                if "focus" in msg:
                    if isinstance(msg["focus"], str) and re.fullmatch(
                        r"body|[A-Z]\d{1,3}|(title|notes|subtitle):\d{1,3}",
                        msg["focus"],
                    ):
                        await asyncio.to_thread(refresh)
                        peer.target = msg["focus"]
                        cursor = msg.get("cursor")
                        peer.cursor = None
                        if (
                            peer.target == "body"
                            and isinstance(cursor, list)
                            and len(cursor) == 3
                            and all(type(n) is int for n in cursor)
                            and 0 <= cursor[0] <= cursor[1] <= 100000
                            and 0 <= cursor[2] <= seq
                        ):
                            peer.cursor = cursor
                        signal()
                    continue
                await asyncio.to_thread(refresh)
                try:
                    cmd = Command.model_validate(msg)
                    n = await asyncio.to_thread(store.apply, doc, authorized, cmd)
                    signal(True)
                    await ws.send_json({"type": "ack", "op": cmd.op, "seq": n})
                except (Problem, ValidationError) as exc:
                    await ws.send_json(
                        {
                            "type": "error",
                            "op": str(msg.get("op", ""))[:64],
                            "message": str(exc)
                            if isinstance(exc, Problem)
                            else "操作格式不支持",
                        }
                    )
                    peer.dirty = True
                    peer.wake.set()
        except Problem:
            await ws.close(4403)
        except (ValueError, KeyError, TypeError):
            await ws.close(1008)
        except (WebSocketDisconnect, OSError):
            pass
        finally:
            for task in (pending, notify):
                if task:
                    task.cancel()
            room.discard(peer)
            signal()
            if not room:
                rooms.pop(doc, None)

    app.include_router(router)
    app.mount(
        "/office-static",
        StaticFiles(directory=DIST, check_dir=False),
        name="office-static",
    )


def install_homepage(app):
    """Called explicitly by the homepage factory for a single worker deployment."""
    from app.accounts import USER_COOKIE
    from app.teams import database, require
    from fastapi import Depends, Request

    settings = app.state.settings
    store = Store(settings.db_path)
    # Remains active when the optional UI is switched off.
    with store.db(True) as db:
        db.execute("""
        CREATE TRIGGER IF NOT EXISTS office_team_cleanup AFTER DELETE ON team
        BEGIN
          DELETE FROM office_events WHERE doc IN (SELECT id FROM office_docs WHERE team=OLD.id);
          DELETE FROM office_versions WHERE doc IN (SELECT id FROM office_docs WHERE team=OLD.id);
          DELETE FROM office_docs WHERE team=OLD.id;
        END""")
    session_dependency = Depends(database)

    def identity(ws):
        token = ws.cookies.get(USER_COOKIE, "")

        def authorize(db, team):
            row = db.execute(
                """SELECT u.id,u.name,t.user_id,m.role,m.created_at
              FROM user_session s JOIN user u ON u.id=s.user_id
              JOIN team t ON t.id=? JOIN user owner ON owner.id=t.user_id
              LEFT JOIN team_member m ON m.team_id=t.id AND m.user_id=u.id
              WHERE s.token_hash=? AND s.expires_at>? AND NOT u.disabled AND NOT owner.disabled""",
                (team, digest(token), time.time()),
            ).fetchone()
            check(
                token and row and (row[0] == row[2] or row[3] in ("edit", "view")),
                "无权限",
            )
            return Actor(
                row[0],
                row[1],
                "owner" if row[0] == row[2] else row[3],
                0 if row[0] == row[2] else row[4],
            )

        return authorize

    mount(
        app,
        store,
        identity,
        lambda ws: ws.headers.get("origin", "") in settings.origins,
    )

    @app.get("/api/teams/{team}/office")
    def listing(team: str, request: Request, session=session_dependency):
        require(request, session, team)
        with store.db() as db:
            return [
                {"id": d, "format": fmt, "title": name}
                for d, fmt, name in db.execute(
                    "SELECT id,fmt,json_extract(state,'$.values.name') FROM office_docs WHERE team=? ORDER BY rowid DESC",
                    (team,),
                )
            ]

    @app.post("/api/teams/{team}/office")
    def new(team: str, request: Request, body: dict, session=session_dependency):
        _, role, user = require(request, session, team, write=True, role="edit")
        try:
            return {
                "id": store.create(
                    team,
                    body.get("format"),
                    Actor(user.id, user.name, role),
                    authorize=identity(request),
                )
            }
        except Problem as exc:
            raise HTTPException(422, str(exc)) from exc
