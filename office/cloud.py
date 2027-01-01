"""Private version-bound drive drafts using the host's virtual file system."""

import hashlib
import json
import secrets
import time
from pathlib import Path
from tempfile import NamedTemporaryFile

from fastapi import Depends, HTTPException, Request

from .cloud_files import LIMIT, PreviewLimit, ReadOnlyPreview, export_file, import_file
from .store import Actor, Problem, check, digest, dump

PREFIX = "drive:"
LIFETIME = 30 * 86400


def authorize_drive(db, scope, token, team_auth):
    row = db.execute(
        """SELECT u.id,u.name,d.team,d.readonly,d.created,u.avatar FROM user_session s
        JOIN user u ON u.id=s.user_id JOIN office_drive d ON d.owner=u.id
        WHERE d.scope=? AND s.token_hash=? AND s.expires_at>? AND NOT u.disabled""",
        (scope, digest(token), time.time()),
    ).fetchone()
    check(token and row, "无权限")
    uid, name, team, ro, created, avatar = row
    if team:
        actor = team_auth(db, team)
        check(actor.since <= created, "成员身份已变更")
        ro = ro or actor.role == "view"
    return Actor(uid, name, "view" if ro else "owner", avatar=avatar or "")


def install_cloud(app, store, identity):
    from app.drive import paths
    from app.drive.routes import database, user_drive
    from app.drive.vfs import spool_dir

    with store.db(True) as db:
        db.executescript("""
        CREATE TABLE IF NOT EXISTS office_drive(
          scope TEXT PRIMARY KEY, doc TEXT NOT NULL UNIQUE, owner TEXT NOT NULL, team TEXT NOT NULL,
          path TEXT NOT NULL, fingerprint TEXT NOT NULL, readonly INTEGER NOT NULL, created REAL NOT NULL,
          touched REAL NOT NULL, warnings TEXT NOT NULL, UNIQUE(owner,team,path,fingerprint,readonly));
        CREATE TRIGGER IF NOT EXISTS office_drive_clean AFTER DELETE ON office_drive BEGIN
           DELETE FROM office_events WHERE doc=OLD.doc;
           DELETE FROM office_imports WHERE doc=OLD.doc;
           DELETE FROM office_versions WHERE doc=OLD.doc;
           DELETE FROM office_docs WHERE id=OLD.doc;
        END;
        CREATE TRIGGER IF NOT EXISTS office_drive_team AFTER DELETE ON team BEGIN
           DELETE FROM office_drive WHERE team=OLD.id;
        END;
        CREATE TRIGGER IF NOT EXISTS office_drive_user AFTER DELETE ON user BEGIN
           DELETE FROM office_drive WHERE owner=OLD.id;
        END;
        CREATE TRIGGER IF NOT EXISTS office_drive_member AFTER DELETE ON team_member BEGIN
           DELETE FROM office_drive WHERE team=OLD.team_id AND owner=OLD.user_id;
        END;
        """)
    dep = Depends(database)

    @app.post("/api/drive/office")
    def open_file(request: Request, body: dict, session=dep):
        user, drive = user_drive(request, session, write=True)
        team = request.query_params.get("team", "")
        if not isinstance(body.get("path"), str):
            raise HTTPException(422, "请选择文件")
        path = paths.clean(body["path"])
        name = paths.name(path)
        fmt = Path(name).suffix.lower()[1:]
        entry = drive.stat(path)
        if fmt not in ("docx", "xlsx", "pptx") or entry.is_dir or entry.size > LIMIT:
            raise HTTPException(
                422, "可在线打开不超过 16 MB 的 DOCX、XLSX 和 PPTX 文件"
            )
        mount, _ = drive.resolve(path)
        ro = bool(mount.read_only or mount.backend.read_only)
        with drive.open_read(path) as src:
            data = src.read(LIMIT + 1)
        fingerprint = hashlib.sha256(data).hexdigest()
        try:
            values, warnings = import_file(data, fmt)
        except ReadOnlyPreview as preview:
            return {"preview": preview.sheets}
        except PreviewLimit as exc:
            raise HTTPException(422, f"{exc}，请下载原件查看。") from exc
        except Exception as exc:
            raise HTTPException(
                422,
                "无法解析此文件或文件包含不支持的内容，请下载原件查看。",
            ) from exc
        values["name"] = Path(name).stem[:100].strip() or "未命名"
        now = time.time()
        with store.db(True) as db:
            db.execute("DELETE FROM office_drive WHERE touched<?", (now - LIFETIME,))
            row = db.execute(
                "SELECT doc FROM office_drive WHERE owner=? AND team=? AND path=? AND fingerprint=? AND readonly=?",
                (user.id, team, path, fingerprint, ro),
            ).fetchone()
            if row:
                db.execute(
                    "UPDATE office_drive SET touched=? WHERE doc=?", (now, row[0])
                )
                return {"id": row[0]}
            if (
                db.execute(
                    "SELECT count(*) FROM office_drive WHERE owner=?", (user.id,)
                ).fetchone()[0]
                >= 100
            ):
                raise HTTPException(409, "个人编辑副本已达上限，请先清理旧副本")
            doc = secrets.token_urlsafe(18)
            scope = PREFIX + doc
            db.execute(
                "INSERT INTO office_drive VALUES(?,?,?,?,?,?,?,?,?,?)",
                (
                    scope,
                    doc,
                    user.id,
                    team,
                    path,
                    fingerprint,
                    ro,
                    now,
                    now,
                    dump(warnings),
                ),
            )
            identity(request)(db, scope)
            state = {
                "values": values,
                "rev": {},
                "seq": 0,
                "content": 0,
                "epoch": 1,
                "head": "",
                "threads": {},
                "suggestions": {},
                "review": None,
            }
            db.execute(
                "INSERT INTO office_docs VALUES(?,?,?,?)",
                (doc, scope, fmt, dump(state)),
            )
        return {"id": doc}

    @app.post("/api/office/drive/{doc}")
    def operation(doc: str, request: Request, body: dict, session=dep):
        action = body.get("action")
        with store.db() as db:
            row = db.execute(
                "SELECT team,path,warnings FROM office_drive WHERE doc=?", (doc,)
            ).fetchone()
        if not row:
            raise HTTPException(404)
        team, path, warnings = row
        user, drive = user_drive(request, session, write=True, team=team)
        try:
            snap = store.read(doc, identity(request))
        except Problem as exc:
            raise HTTPException(403, "文档不可用") from exc
        if action == "info":
            return {
                "name": paths.name(path),
                "warnings": json.loads(warnings),
                "team": team,
            }
        if action == "discard":
            with store.db(True) as db:
                db.execute(
                    "DELETE FROM office_drive WHERE doc=? AND owner=?", (doc, user.id)
                )
            return {"ok": True}
        if action != "copy" or snap["actor"]["role"] == "view":
            raise HTTPException(403)
        state = snap["state"]
        if state["seq"] != body.get("seq"):
            raise HTTPException(409, "请等待同步完成后再保存")
        fmt = snap["fmt"]
        try:
            blob = export_file(state["values"], fmt)
        except Exception as exc:
            raise HTTPException(422, "当前格式无法导出，请检查文件内容") from exc
        name = (
            state["values"]["name"][:60] + "-副本-" + secrets.token_hex(5) + "." + fmt
        )
        dest = paths.join(paths.parent(path), paths.check_name(name))
        if drive.exists(dest):
            raise HTTPException(409, "文件重名，请重试")
        folder = spool_dir(app.state.settings)
        folder.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=folder, delete=False) as tmp:
            tmp.write(blob)
        try:
            drive.write(dest, Path(tmp.name))
        finally:
            Path(tmp.name).unlink(missing_ok=True)
        return {"name": name}
