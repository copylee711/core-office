"""Ordered document transactions. Trusted actors are supplied by the host."""

from __future__ import annotations

import hashlib
import json
import re
import secrets
import sqlite3
import time
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field

FORMATS = ("docx", "xlsx", "pptx")
TARGETS = {
    "docx": r"body",
    "xlsx": r"[A-Z](?:[1-9]\d?|100)",
    "pptx": r"(?:title|subtitle|notes):(?:[1-9]\d?|100)",
}
STYLES = {
    "bold": "1",
    "italic": "1",
    "underline": "1",
    "strike": "1",
    "align": "left|center|right|justify",
    "size": r"[1-9]\d?|1[0-4]\d|10\.5",
    "font": "等线|宋体|黑体|微软雅黑|楷体|Calibri|Arial|Times New Roman",
    "color": "#[0-9a-fA-F]{6}",
    "fill": "#[0-9a-fA-F]{6}",
}


class Problem(Exception):
    pass


def check(condition, reason="版本冲突，请核对后重试"):
    if not condition:
        raise Problem(reason)


def dump(obj):
    return json.dumps(obj, sort_keys=True, ensure_ascii=False, separators=(",", ":"))


def digest(text):
    return hashlib.sha256(text.encode()).hexdigest()


@dataclass(frozen=True)
class Actor:
    id: str
    name: str
    role: str
    since: float = 0


class Command(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    op: str = Field(pattern=r"^[\w-]{8,64}$")
    kind: Literal[
        "set",
        "undo",
        "redo",
        "comment",
        "reply",
        "resolve",
        "reopen",
        "suggest",
        "accept",
        "reject",
        "version",
        "restore",
        "submit",
        "approve",
        "return",
    ]
    target: str = Field(default="", max_length=60)
    value: str = Field(default="", max_length=50000)
    base: int = Field(default=0, ge=0, le=2**53)
    ref: int = Field(default=0, ge=0, le=2**53)
    epoch: int = Field(default=1, ge=1)
    start: int = Field(default=0, ge=0, le=50000)
    end: int = Field(default=0, ge=0, le=50000)


def splice(before, after):
    start = 0
    while start < min(len(before), len(after)) and before[start] == after[start]:
        start += 1
    end, stop = len(before), len(after)
    while end > start and stop > start and before[end - 1] == after[stop - 1]:
        end -= 1
        stop -= 1
    return start, end, after[start:stop]


def merge(old, proposed, current):
    """Rebase a single contiguous edit. Overlapping edits need explicit review."""
    a, b, s = splice(old, proposed)
    x, y, t = splice(old, current)
    if y <= a:
        a += len(t) - (y - x)
        b += len(t) - (y - x)
    elif x < b:
        raise Problem("同一段内容已被修改，请对照两个版本")
    return current[:a] + s + current[b:]


def validate(fmt, target, value, state):
    check("\x00" not in value, "内容无效")
    if target == "name":
        check(
            0 < len(value.strip()) <= 100 and not re.search(r"[/\\\r\n]", value),
            "名称无效",
        )
        return
    if target == "slides" and fmt == "pptx":
        check(
            value.isascii()
            and value.isdigit()
            and len(value) <= 3
            and int(value) == int(state["values"].get("slides", "1")) + 1
            and int(value) <= 100,
            "幻灯片数量无效",
        )
        return
    obj, _, prop = target.partition("@")
    check(re.fullmatch(TARGETS[fmt], obj), "位置无效")
    if fmt == "pptx":
        check(
            int(obj.split(":")[1]) <= int(state["values"].get("slides", "1")),
            "幻灯片不存在",
        )
    if "@" in target:
        check(
            prop in STYLES and (not value or re.fullmatch(STYLES[prop], value)),
            "格式无效",
        )
    check(len(value) <= (50000 if fmt == "docx" else 4000), "内容过长")


class Store:
    def __init__(self, path):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.db() as db:
            db.executescript("""
            CREATE TABLE IF NOT EXISTS office_docs (
              id TEXT PRIMARY KEY, team TEXT NOT NULL, fmt TEXT NOT NULL, state TEXT NOT NULL);
            CREATE INDEX IF NOT EXISTS office_team ON office_docs(team);
            CREATE TABLE IF NOT EXISTS office_events (
              doc TEXT, seq INTEGER, actor TEXT, op TEXT, stamp REAL, request TEXT, payload TEXT, hash TEXT,
              PRIMARY KEY(doc,seq), UNIQUE(doc,actor,op));
            CREATE TABLE IF NOT EXISTS office_versions (
              doc TEXT, seq INTEGER, body TEXT, PRIMARY KEY(doc,seq));
            """)

    @contextmanager
    def db(self, write=False):
        db = sqlite3.connect(self.path, timeout=5)
        try:
            db.execute("BEGIN IMMEDIATE" if write else "BEGIN")
            yield db
            db.commit()
        finally:
            db.close()

    def create(self, team, fmt, actor, doc=None, authorize=None):
        check(actor.role in ("owner", "edit") and fmt in FORMATS, "无法创建")
        doc = doc or secrets.token_urlsafe(15)
        state = {
            "values": {"name": "Untitled"},
            "rev": {},
            "seq": 0,
            "content": 0,
            "epoch": 1,
            "head": "",
            "threads": {},
            "suggestions": {},
            "review": None,
        }
        with self.db(True) as db:
            if authorize:
                check(authorize(db, team).role in ("owner", "edit"), "需要编辑权限")
            db.execute(
                "INSERT INTO office_docs VALUES(?,?,?,?)", (doc, team, fmt, dump(state))
            )
        return doc

    def load(self, db, doc):
        row = db.execute(
            "SELECT team,fmt,state FROM office_docs WHERE id=?", (doc,)
        ).fetchone()
        check(row, "文档不可用")
        return row[0], row[1], json.loads(row[2])

    def read(self, doc, authorize, after=0, before=2**53):
        with self.db() as db:
            team, fmt, s = self.load(db, doc)
            user = authorize(db, team)
            history = []
            if user.role != "view":
                history = [
                    json.loads(row[0])
                    for row in db.execute(
                        "SELECT payload FROM office_events WHERE doc=? AND stamp>=? AND seq>? AND seq<? ORDER BY seq DESC LIMIT 40",
                        (doc, user.since, after, before),
                    )
                ]
            else:
                s.pop("suggestions")
                s.pop("threads")
                s.pop("review")
            if user.role != "view":
                for key in ("threads", "suggestions"):
                    s[key] = {
                        k: v for k, v in s[key].items() if v["stamp"] >= user.since
                    }
            return {
                "state": s,
                "events": history,
                "actor": vars(user),
                "fmt": fmt,
                "team": team,
            }

    def apply(self, doc, authorize, c: Command):
        with self.db(True) as db:
            team, fmt, s = self.load(db, doc)
            u = authorize(db, team)
            check(u.role in ("owner", "edit"), "只读成员无法修改")
            fingerprint = digest(dump(c.model_dump()))
            prior = db.execute(
                "SELECT request,seq FROM office_events WHERE doc=? AND actor=? AND op=?",
                (doc, u.id, c.op),
            ).fetchone()
            if prior:
                check(prior[0] == fingerprint, "操作编号重复")
                return prior[1]
            check(c.epoch == s["epoch"], "文档已恢复，请重新核对")
            seq = s["seq"] + 1
            now = time.time()

            def find(n):
                row = db.execute(
                    "SELECT payload FROM office_events WHERE doc=? AND seq=? AND stamp>=?",
                    (doc, n, u.since),
                ).fetchone()
                check(row, "记录不可用")
                return json.loads(row[0])

            ref = str(c.ref)
            target, value = c.target, c.value
            vals, rev = s["values"], s["rev"]
            e = {
                "seq": seq,
                "actor": u.id,
                "name": u.name,
                "role": u.role,
                "stamp": now,
                "kind": c.kind,
                "ref": c.ref,
                "op": c.op,
                "prev": s["head"],
                "base": c.base,
                "epoch": c.epoch,
            }

            def write(key, new):
                check(vals.get(key, "") != new, "内容未改变")
                e.update(target=key, before=vals.get(key, ""), after=new)
                if key == "body":
                    left, right, text = splice(e["before"], new)
                    e["change"] = {
                        "start": left,
                        "removed": e["before"][left:right],
                        "inserted": text,
                    }
                    for thread in s["threads"].values():
                        anchor = thread.get("anchor")
                        if not anchor or anchor.get("lost"):
                            continue
                        if right <= anchor["start"]:
                            delta = len(text) - (right - left)
                            anchor["start"] += delta
                            anchor["end"] += delta
                        elif left < anchor["end"]:
                            anchor["lost"] = True
                vals[key] = new
                rev[key] = seq
                s.update(content=seq, review=None)

            if c.kind in ("set", "suggest", "comment"):
                validate(
                    fmt,
                    target,
                    value if c.kind != "comment" else vals.get(target, ""),
                    s,
                )
                current = rev.get(target, 0)
                if c.kind == "set":
                    if c.base != current:
                        check(target == "body" and c.base < current)
                        old = (
                            find(c.base)
                            if c.base
                            else {
                                "kind": "set",
                                "target": "body",
                                "after": "",
                                "epoch": s["epoch"],
                            }
                        )
                        check(
                            old.get("target") == target
                            and old["kind"] in ("set", "accept", "undo", "redo")
                            and old["epoch"] == s["epoch"]
                        )
                        value = merge(old["after"], value, vals.get(target, ""))
                        validate(fmt, target, value, s)
                    write(target, value)
                elif c.kind == "suggest":
                    check(current == c.base and value != vals.get(target, ""))
                    e.update(target=target, before=vals.get(target, ""), after=value)
                    s["suggestions"][str(seq)] = {**e, "status": "pending"}
                else:
                    check(
                        current == c.base and 0 < len(value.strip()) <= 2000,
                        "请核对批注及对应内容",
                    )
                    e.update(target=target, text=value)
                    if target == "body" and c.end:
                        body = vals.get("body", "")
                        check(c.start < c.end <= len(body), "选区无效")
                        e["anchor"] = {
                            "start": c.start,
                            "end": c.end,
                            "quote": body[c.start : c.end][:160],
                        }
                    s["threads"][str(seq)] = {**e, "resolved": False, "replies": []}
            elif c.kind in ("reply", "resolve", "reopen"):
                t = s["threads"].get(ref)
                check(t and t["stamp"] >= u.since, "讨论不可用")
                e.update(target=t["target"])
                if c.kind == "reply":
                    check(
                        not t["resolved"] and 0 < len(value.strip()) <= 2000, "不能回复"
                    )
                    e.update(text=value)
                    t["replies"].append(e.copy())
                else:
                    check(t["resolved"] == (c.kind == "reopen"))
                    t["resolved"] = not t["resolved"]
            elif c.kind in ("accept", "reject"):
                p = s["suggestions"].get(ref)
                check(
                    p and p["stamp"] >= u.since and p["status"] == "pending",
                    "建议已处理或不可见",
                )
                check(p["actor"] != u.id or c.kind == "reject", "不能自行采纳")
                target = p["target"]
                e.update(target=target, author=p["actor"], authorName=p["name"])
                if c.kind == "accept":
                    check(rev.get(target, 0) == p["base"], "原文已变化，请重新提出建议")
                    validate(fmt, target, p["after"], s)
                    write(target, p["after"])
                p.update(status=c.kind, by=u.name)
            elif c.kind in ("undo", "redo"):
                prev = find(c.ref)
                check(
                    prev["actor"] == u.id
                    and prev["kind"]
                    in (("set", "redo") if c.kind == "undo" else ("undo",))
                    and prev["epoch"] == s["epoch"],
                    "只能撤销自己的修改",
                )
                target = prev["target"]
                check(target != "slides", "不能撤销新增幻灯片")
                restored = prev["before"]
                if rev.get(target) != c.ref:
                    check(
                        target == "body" and c.kind == "undo",
                        "有后续修改，已保护队友的内容",
                    )
                    # Only commute across other people's non-overlapping edits.
                    rows = db.execute(
                        "SELECT payload FROM office_events WHERE doc=? AND seq>? ORDER BY seq LIMIT 101",
                        (doc, c.ref),
                    ).fetchall()
                    check(len(rows) <= 100, "请在历史中对照较早的版本")
                    old = prev["after"]
                    for row in rows:
                        later = json.loads(row[0])
                        if later.get("target") != "body" or later["kind"] not in (
                            "set",
                            "accept",
                            "undo",
                            "redo",
                        ):
                            continue
                        check(later["actor"] != u.id, "请先撤销自己的较新修改")
                        restored = merge(old, restored, later["after"])
                        old = later["after"]
                    validate(fmt, target, restored, s)
                write(target, restored)
            elif c.kind == "version":
                check(
                    0 < len(value.strip()) <= 80 and c.base == s["content"],
                    "请确认版本名及最新内容",
                )
                e.update(text=value, snapshot=digest(dump(vals)))
                db.execute(
                    "INSERT INTO office_versions VALUES(?,?,?)", (doc, seq, dump(vals))
                )
            elif c.kind == "restore":
                check(
                    u.role == "owner"
                    and c.base == s["seq"]
                    and 0 < len(value.strip()) <= 200,
                    "仅所有者可恢复最新核对的版本，请填写原因",
                )
                version = find(c.ref)
                check(version["kind"] == "version")
                raw = db.execute(
                    "SELECT body FROM office_versions WHERE doc=? AND seq=?",
                    (doc, c.ref),
                ).fetchone()[0]
                check(digest(raw) == version["snapshot"], "版本校验失败")
                db.execute(
                    "INSERT INTO office_versions VALUES(?,?,?)", (doc, seq, dump(vals))
                )
                restored = json.loads(raw)
                e.update(
                    text=value,
                    beforeHash=digest(dump(vals)),
                    snapshot=version["snapshot"],
                )
                s.update(
                    values=restored,
                    rev={k: seq for k in restored},
                    epoch=s["epoch"] + 1,
                    content=seq,
                    review=None,
                    threads={},
                    suggestions={},
                )
            elif c.kind in ("submit", "approve", "return"):
                check(c.base == s["content"] and c.base > 0)
                review = s["review"]
                if c.kind == "submit":
                    check(not review or review["status"] == "return", "已送审")
                    review = {
                        "seq": seq,
                        "author": u.id,
                        "name": u.name,
                        "content": c.base,
                    }
                else:
                    check(
                        review
                        and review["seq"] == c.ref
                        and review["status"] == "submit"
                        and review["author"] != u.id,
                        "需要另一位成员审阅",
                    )
                    if c.kind == "approve":
                        check(
                            all(
                                p["status"] != "pending"
                                for p in s["suggestions"].values()
                            ),
                            "仍有未处理建议",
                        )
                e.update(snapshot=digest(dump(vals)))
                s["review"] = {**review, "status": c.kind, "by": u.name}
            e.update(content=s["content"])
            payload = dump(e)
            s.update(seq=seq, head=digest(payload))
            state = dump(s)
            check(len(state.encode()) < 2_000_000, "草稿达到容量限制")
            db.execute(
                "INSERT INTO office_events VALUES(?,?,?,?,?,?,?,?)",
                (doc, seq, u.id, c.op, now, fingerprint, payload, s["head"]),
            )
            db.execute("UPDATE office_docs SET state=? WHERE id=?", (state, doc))
            return seq

    def verify(self, doc):
        with self.db() as db:
            _, _, s = self.load(db, doc)
            head = ""
            seq = 0
            values = {}
            for n, raw, h in db.execute(
                "SELECT seq,payload,hash FROM office_events WHERE doc=? ORDER BY seq",
                (doc,),
            ):
                e = json.loads(raw)
                check(
                    n == seq + 1 == e["seq"] and e["prev"] == head and digest(raw) == h,
                    "历史校验失败",
                )
                if n == 1:
                    values = {"name": "Untitled"}
                if e["kind"] in ("set", "undo", "redo", "accept"):
                    check(values.get(e["target"], "") == e["before"], "差异校验失败")
                    values[e["target"]] = e["after"]
                if e["kind"] == "restore":
                    raw = db.execute(
                        "SELECT body FROM office_versions WHERE doc=? AND seq=?",
                        (doc, e["ref"]),
                    ).fetchone()[0]
                    check(digest(raw) == e["snapshot"], "快照校验失败")
                    values = json.loads(raw)
                head, seq = h, n
            check(
                (head, seq) == (s["head"], s["seq"])
                and (not seq or values == s["values"]),
                "内容校验失败",
            )
            return seq
