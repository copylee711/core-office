import asyncio
import base64
import hashlib
import json
import re
import time
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from zipfile import BadZipFile

from docx.opc.exceptions import PackageNotFoundError
from fastapi import APIRouter, HTTPException, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from lxml.etree import XMLSyntaxError
from PIL import Image
from pydantic import ValidationError

from . import docx_io, pptx_io, word, xlsx_io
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
        preview = None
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
                    "avatar": p.actor.avatar,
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
                if len(raw) > 8_100_000 or count > 60:
                    await ws.close(1008)
                    return
                msg = json.loads(raw)
                if not isinstance(msg, dict):
                    raise TypeError()
                if "file" in msg:
                    await asyncio.to_thread(refresh)
                    try:
                        snap = await asyncio.to_thread(store.read, doc, authorized, seq)
                        check(
                            snap["fmt"] in ("docx", "xlsx", "pptx")
                            and peer.actor.role != "view",
                            "无权操作",
                        )
                        if snap["fmt"] == "pptx":
                            s = snap["state"]
                            vals = s["values"]
                            if msg["file"] == "save":
                                data = await asyncio.to_thread(
                                    pptx_io.write_pptx, vals
                                )
                                await ws.send_json(
                                    {
                                        "type": "download",
                                        "original": False,
                                        "name": vals["name"],
                                        "ext": "pptx",
                                        "data": base64.b64encode(data).decode(),
                                        "rev": s["content"],
                                    }
                                )
                            elif msg["file"] == "open":
                                if not isinstance(msg.get("data"), str):
                                    raise ValueError("文档数据无效")
                                raw_file = base64.b64decode(
                                    msg["data"], validate=True
                                )
                                parsed_vals, warnings = await asyncio.to_thread(
                                    pptx_io.read_pptx, raw_file
                                )
                                await ws.send_json(
                                    {
                                        "type": "pptxPreview",
                                        "values": parsed_vals,
                                        "warnings": warnings,
                                        "base": s["content"],
                                        "epoch": s["epoch"],
                                    }
                                )
                            else:
                                raise ValueError("文档操作不支持")
                            continue
                        if snap["fmt"] == "xlsx":
                            s = snap["state"]
                            vals = s["values"]
                            if msg["file"] == "save":
                                data = await asyncio.to_thread(
                                    xlsx_io.write_xlsx, vals
                                )
                                await ws.send_json(
                                    {
                                        "type": "download",
                                        "original": False,
                                        "name": vals["name"],
                                        "ext": "xlsx",
                                        "data": base64.b64encode(data).decode(),
                                        "rev": s["content"],
                                    }
                                )
                            elif msg["file"] == "open":
                                if not isinstance(msg.get("data"), str):
                                    raise ValueError("文档数据无效")
                                raw_file = base64.b64decode(
                                    msg["data"], validate=True
                                )
                                parsed_vals, warnings = await asyncio.to_thread(
                                    xlsx_io.read_xlsx, raw_file
                                )
                                await ws.send_json(
                                    {
                                        "type": "xlsxPreview",
                                        "values": parsed_vals,
                                        "warnings": warnings,
                                        "base": s["content"],
                                        "epoch": s["epoch"],
                                    }
                                )
                            else:
                                raise ValueError("文档操作不支持")
                            continue
                        if msg["file"] == "open":
                            if not isinstance(msg.get("data"), str):
                                raise ValueError("文档数据无效")
                            preview = None
                            raw_file = base64.b64decode(msg["data"], validate=True)
                            ext_comments = []
                            (
                                model,
                                warnings,
                                revised_model,
                                ext_revs,
                            ) = await asyncio.to_thread(
                                docx_io.read_docx_with_revisions,
                                raw_file,
                                ext_comments,
                            )
                            await asyncio.to_thread(refresh)
                            preview = (
                                snap["state"]["epoch"],
                                snap["state"]["rev"].get("body", 0),
                                word.encode(model),
                                raw_file,
                                (word.encode(revised_model), ext_revs)
                                if revised_model and ext_revs
                                else None,
                                ext_comments or None,
                            )
                            await ws.send_json(
                                {
                                    "type": "preview",
                                    "model": model,
                                    "warnings": warnings,
                                    "revisions": len(ext_revs),
                                    "comments": len(ext_comments),
                                    "hash": hashlib.sha256(raw_file).hexdigest(),
                                    "base": snap["state"]["rev"].get("body", 0),
                                    "epoch": snap["state"]["epoch"],
                                }
                            )
                        elif msg["file"] == "save":
                            s = snap["state"]
                            vals = s["values"]
                            model = (
                                json.loads(vals["_word"])
                                if vals.get("_word")
                                else word.plain(vals.get("body", ""), vals)
                            )
                            data = await asyncio.to_thread(
                                store.original, doc, authorized, s
                            )
                            body_rev = s["rev"].get("body", 0)
                            visible_comments = [
                                t
                                for t in s.get("threads", {}).values()
                                if t.get("target") == "body"
                                and t.get("stamp", 0) >= peer.actor.since
                            ]
                            has_collab_comments = await asyncio.to_thread(
                                store.has_comment_changes, doc, body_rev
                            )
                            original = data is not None and not has_collab_comments
                            if not original:
                                pending_revs = [
                                    p
                                    for p in s.get("suggestions", {}).values()
                                    if p.get("status") == "pending"
                                    and p.get("target") == "body"
                                    and p.get("base") == body_rev
                                    and p.get("stamp", 0) >= peer.actor.since
                                ]
                                data = await asyncio.to_thread(
                                    docx_io.write_docx,
                                    model,
                                    pending_revs or None,
                                    visible_comments or None,
                                )
                            command = Command(
                                kind="export",
                                op=uuid.uuid4().hex,
                                base=s["content"],
                                epoch=s["epoch"],
                            )
                            await asyncio.to_thread(
                                store.apply,
                                doc,
                                authorized,
                                command,
                                hashlib.sha256(data).hexdigest(),
                                original_export=original,
                            )
                            signal(True)
                            await ws.send_json(
                                {
                                    "type": "download",
                                    "original": original,
                                    "name": vals["name"],
                                    "data": base64.b64encode(data).decode(),
                                    "rev": s["content"],
                                }
                            )
                        else:
                            raise ValueError("文档操作不支持")
                    except (
                        Problem,
                        ValueError,
                        KeyError,
                        TypeError,
                        BadZipFile,
                        OSError,
                        PackageNotFoundError,
                        XMLSyntaxError,
                        Image.DecompressionBombError,
                    ) as exc:
                        await asyncio.to_thread(refresh)
                        await ws.send_json(
                            {
                                "type": "fileError",
                                "message": str(exc)
                                if isinstance(exc, Problem)
                                or (
                                    isinstance(exc, ValueError)
                                    and str(exc).startswith(("文档", "暂不", "包含"))
                                )
                                else "文件处理失败。请检查格式、大小和图片，原稿未修改。",
                            }
                        )
                    continue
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
                        r"body|(?:s[1-9]\d?!)?[A-Z]\d{1,3}|(title|notes|subtitle|extra):\d{1,3}",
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
                    n = await asyncio.to_thread(
                        store.apply, doc, authorized, cmd, preview=preview
                    )
                    if cmd.source:
                        preview = None
                    signal(True)
                    await ws.send_json({"type": "ack", "op": cmd.op, "seq": n})
                except (Problem, ValidationError, ValueError, RecursionError) as exc:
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

    from .cloud import PREFIX, authorize_drive, install_cloud

    settings = app.state.settings
    store = Store(settings.db_path)
    # Remains active when the optional UI is switched off.
    with store.db(True) as db:
        db.execute("""
        CREATE TRIGGER IF NOT EXISTS office_team_cleanup AFTER DELETE ON team
        BEGIN
          DELETE FROM office_imports WHERE doc IN (SELECT id FROM office_docs WHERE team=OLD.id);
          DELETE FROM office_events WHERE doc IN (SELECT id FROM office_docs WHERE team=OLD.id);
          DELETE FROM office_versions WHERE doc IN (SELECT id FROM office_docs WHERE team=OLD.id);
          DELETE FROM office_docs WHERE team=OLD.id;
        END""")
    session_dependency = Depends(database)

    def identity(ws):
        token = ws.cookies.get(USER_COOKIE, "")

        def authorize(db, team):
            if team.startswith(PREFIX):
                return authorize_drive(db, team, token, authorize)
            row = db.execute(
                """SELECT u.id,u.name,t.user_id,m.role,m.created_at,u.avatar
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
                row[5] or "",
            )

        return authorize

    install_cloud(app, store, identity)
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
