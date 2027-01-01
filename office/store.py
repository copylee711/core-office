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

from . import word

FORMATS = ("docx", "xlsx", "pptx")
TARGETS = {
    "docx": r"body",
    "xlsx": r"(?:(?:s[1-9]\d?!)?(?:[A-Z](?:[1-9]\d?|100)|colW:[A-Z]|rowH:(?:[1-9]\d?|100)|freeze)|sheets|cf|dv|charts|names)",
    "pptx": r"(?:title|subtitle|notes|extra|layout|transition|anim|shapes|hidden|bg):(?:[1-9]\d?|100)|theme|slideOrder|footer|master",
}
STYLES = {
    "bold": "1",
    "italic": "1",
    "underline": "1",
    "strike": "1",
    "align": "left|center|right|justify",
    "valign": "top|middle|bottom",
    "wrap": "1",
    "border": "1",
    "span": r"[1-9]\d?x[1-9]\d?",
    "numfmt": "general|currency|percent|comma|fixed0|fixed1|fixed2|fixed3",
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
    avatar: str = ""


class Command(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    op: str = Field(pattern=r"^[\w-]{8,64}$")
    kind: Literal[
        "set",
        "batch",
        "undo",
        "redo",
        "comment",
        "reply",
        "resolve",
        "reopen",
        "delete_comment",
        "track_lock",
        "suggest",
        "accept",
        "reject",
        "version",
        "restore",
        "submit",
        "approve",
        "return",
        "export",
    ]
    target: str = Field(default="", max_length=60)
    value: str = Field(default="", max_length=350000)
    ops: list[dict[str, str]] = Field(default_factory=list, max_length=250)
    base: int = Field(default=0, ge=0, le=2**53)
    ref: int = Field(default=0, ge=0, le=2**53)
    epoch: int = Field(default=1, ge=1)
    rich: str = Field(default="", max_length=440000)
    source: str = Field(default="", max_length=180)
    start: int = Field(default=0, ge=0, le=50000)
    end: int = Field(default=0, ge=0, le=50000)


def _is_boundary(item):
    return item == "\n" or (isinstance(item, tuple) and item[0] is None)


def splice(before, after):
    start = 0
    while start < min(len(before), len(after)) and before[start] == after[start]:
        start += 1
    end, stop = len(before), len(after)
    while end > start and stop > start and before[end - 1] == after[stop - 1]:
        end -= 1
        stop -= 1
    inserted = after[start:stop]
    if start < end and not inserted:
        s, e = start, end
        while s > 0 and before[s - 1] == before[e - 1]:
            s -= 1
            e -= 1
            if _is_boundary(before[s]) or (s == 0 and _is_boundary(before[e - 1])):
                start, end = s, e
                break
    elif start == end and inserted and not _is_boundary(inserted[0]):
        s, ins = start, inserted
        while s > 0 and before[s - 1] == ins[-1]:
            s -= 1
            ins = ins[-1:] + ins[:-1]
            if _is_boundary(ins[0]):
                start = end = s
                inserted = ins
                break
    return start, end, inserted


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
    if fmt == "xlsx" and "@" not in target:
        bare = obj.split("!", 1)[-1]
        if bare.startswith("colW:"):
            check(
                not value or (value.isdigit() and 36 <= int(value) <= 420), "列宽无效"
            )
            return
        if bare.startswith("rowH:"):
            check(
                not value or (value.isdigit() and 18 <= int(value) <= 200), "行高无效"
            )
            return
        if bare == "freeze":
            if value:
                check(re.fullmatch(r"\d{1,2},\d{1,2}", value), "冻结窗格参数无效")
                fr, fc = map(int, value.split(","))
                check(0 <= fr <= 99 and 0 <= fc <= 25, "冻结窗格范围无效")
            return
        if bare == "cf":
            if value:
                try:
                    rules = json.loads(value)
                except ValueError as exc:
                    raise Problem("条件格式规则无效") from exc
                check(isinstance(rules, list) and len(rules) <= 12, "条件格式数量超出限制")
                for rule in rules:
                    check(
                        isinstance(rule, dict)
                        and set(rule) <= {"id", "sheet", "col", "kind", "threshold", "color"}
                        and isinstance(rule.get("id"), str)
                        and re.fullmatch(r"[\w-]{1,32}", rule["id"])
                        and isinstance(rule.get("sheet", "s1"), str)
                        and re.fullmatch(r"s[1-9]\d?", rule.get("sheet", "s1"))
                        and isinstance(rule.get("col"), str)
                        and re.fullmatch(r"[A-Z]", rule["col"])
                        and rule.get("kind") in ("gt", "lt", "dup", "bar")
                        and isinstance(rule.get("threshold", 0), (int, float))
                        and not isinstance(rule.get("threshold", 0), bool)
                        and isinstance(rule.get("color", "#ffc8ce"), str)
                        and re.fullmatch(r"#[0-9a-fA-F]{6}", rule.get("color", "#ffc8ce")),
                        "条件格式属性无效",
                    )
            return
        if bare == "dv":
            if value:
                check(len(value) <= 32000, "数据验证规则过大")
                try:
                    rules = json.loads(value)
                except ValueError as exc:
                    raise Problem("数据验证规则无效") from exc
                check(isinstance(rules, list) and len(rules) <= 30, "数据验证数量超出限制")
                for rule in rules:
                    check(
                        isinstance(rule, dict)
                        and set(rule) <= {"id", "sheet", "range", "kind", "options", "min", "max", "prompt"}
                        and isinstance(rule.get("id"), str)
                        and re.fullmatch(r"[\w-]{1,32}", rule["id"])
                        and isinstance(rule.get("sheet", "s1"), str)
                        and re.fullmatch(r"s[1-9]\d?", rule.get("sheet", "s1"))
                        and isinstance(rule.get("range"), str)
                        and re.fullmatch(
                            r"[A-Z](?:[1-9]\d?|100)(?::[A-Z](?:[1-9]\d?|100))?",
                            rule["range"],
                        )
                        and rule.get("kind") in ("list", "number", "length")
                        and isinstance(rule.get("prompt", ""), str)
                        and len(rule.get("prompt", "")) <= 200,
                        "数据验证属性无效",
                    )
                    if rule["kind"] == "list":
                        opts = rule.get("options")
                        check(
                            isinstance(opts, list)
                            and 1 <= len(opts) <= 50
                            and all(isinstance(o, str) and 0 < len(o) <= 80 for o in opts),
                            "下拉选项无效",
                        )
                    else:
                        mn = rule.get("min")
                        mx = rule.get("max")
                        check(mn is not None or mx is not None, "数值或长度范围无效")
                        if mn is not None:
                            check(
                                isinstance(mn, (int, float)) and not isinstance(mn, bool),
                                "最小值无效",
                            )
                        if mx is not None:
                            check(
                                isinstance(mx, (int, float)) and not isinstance(mx, bool),
                                "最大值无效",
                            )
                        if mn is not None and mx is not None:
                            check(mn <= mx, "最小值不能大于最大值")
            return
        if bare == "charts":
            if value:
                check(len(value) <= 32000, "图表数据过大")
                try:
                    charts = json.loads(value)
                except ValueError as exc:
                    raise Problem("图表数据无效") from exc
                check(isinstance(charts, list) and len(charts) <= 8, "图表数量超出限制")
                for ch in charts:
                    check(
                        isinstance(ch, dict)
                        and set(ch) <= {"id", "sheet", "type", "title", "range", "x", "y", "w", "h"}
                        and isinstance(ch.get("id"), str)
                        and re.fullmatch(r"[\w-]{1,32}", ch["id"])
                        and isinstance(ch.get("sheet", "s1"), str)
                        and re.fullmatch(r"s[1-9]\d?", ch.get("sheet", "s1"))
                        and ch.get("type") in ("bar", "line", "pie")
                        and isinstance(ch.get("title", ""), str)
                        and len(ch.get("title", "")) <= 80
                        and isinstance(ch.get("range"), str)
                        and 1 <= len(ch["range"].strip()) <= 60
                        and all(
                            k not in ch
                            or (
                                isinstance(ch[k], (int, float))
                                and not isinstance(ch[k], bool)
                                and 0 <= ch[k] <= 2000
                            )
                            for k in ("x", "y")
                        )
                        and all(
                            k not in ch
                            or (
                                isinstance(ch[k], (int, float))
                                and not isinstance(ch[k], bool)
                                and 100 <= ch[k] <= 1200
                            )
                            for k in ("w", "h")
                        ),
                        "图表属性无效",
                    )
            return
        if bare == "names":
            if value:
                check(len(value) <= 16000, "名称定义过大")
                try:
                    names = json.loads(value)
                except ValueError as exc:
                    raise Problem("名称定义无效") from exc
                check(isinstance(names, dict) and len(names) <= 40, "自定义名称数量超出限制")
                for k, v in names.items():
                    check(
                        isinstance(k, str)
                        and re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]{0,31}", k)
                        and isinstance(v, str)
                        and 1 <= len(v.strip()) <= 120,
                        "名称定义属性无效",
                    )
            return
        if bare == "sheets":
            try:
                items = json.loads(value)
            except ValueError as exc:
                raise Problem("工作表列表无效") from exc
            check(isinstance(items, list) and 1 <= len(items) <= 12, "工作表数量无效")
            ids = set()
            for item in items:
                check(
                    isinstance(item, dict)
                    and set(item) == {"id", "name"}
                    and isinstance(item["id"], str)
                    and re.fullmatch(r"s[1-9]\d?", item["id"])
                    and item["id"] not in ids
                    and isinstance(item["name"], str)
                    and 0 < len(item["name"].strip()) <= 30,
                    "工作表定义无效",
                )
                ids.add(item["id"])
            return
    if fmt == "pptx" and ":" in obj:
        check(
            int(obj.split(":")[1]) <= int(state["values"].get("slides", "1")),
            "幻灯片不存在",
        )
    if fmt == "pptx" and "@" not in target:
        if obj.startswith("layout:"):
            check(value in ("", "title", "content", "two", "blank"), "版式无效")
        elif obj.startswith("transition:"):
            check(value in ("", "none", "fade", "slide", "zoom"), "切换效果无效")
        elif obj.startswith("anim:"):
            check(value in ("", "none", "fadeIn", "riseUp", "zoomIn"), "动画效果无效")
        elif obj.startswith("hidden:"):
            check(value in ("", "1"), "隐藏状态无效")
        elif obj.startswith("bg:"):
            check(
                not value or re.fullmatch(r"#[0-9a-fA-F]{6}|grad[1-4]", value),
                "背景格式无效",
            )
        elif obj == "slideOrder":
            try:
                order = json.loads(value)
            except ValueError as exc:
                raise Problem("幻灯片顺序无效") from exc
            total = int(state["values"].get("slides", "1"))
            check(
                isinstance(order, list)
                and 1 <= len(order) <= total
                and all(type(n) is int and 1 <= n <= total for n in order)
                and len(set(order)) == len(order),
                "幻灯片顺序无效",
            )
            return
        elif obj == "footer":
            if value:
                try:
                    info = json.loads(value)
                except ValueError as exc:
                    raise Problem("页脚设置无效") from exc
                check(
                    isinstance(info, dict)
                    and set(info) <= {"text", "showNum", "hideTitle"}
                    and isinstance(info.get("text", ""), str)
                    and len(info.get("text", "")) <= 120
                    and isinstance(info.get("showNum", False), bool)
                    and isinstance(info.get("hideTitle", False), bool),
                    "页脚设置无效",
                )
            return
        elif obj == "master":
            if value:
                check(len(value) <= 4000, "母版设置过大")
                try:
                    info = json.loads(value)
                except ValueError as exc:
                    raise Problem("母版设置无效") from exc
                check(
                    isinstance(info, dict)
                    and set(info)
                    <= {
                        "titleFont",
                        "bodyFont",
                        "titleColor",
                        "bodyColor",
                        "accentColor",
                        "defaultBg",
                        "logoText",
                    }
                    and all(
                        k not in info or (isinstance(info[k], str) and len(info[k]) <= 40)
                        for k in ("titleFont", "bodyFont")
                    )
                    and all(
                        k not in info
                        or (isinstance(info[k], str) and re.fullmatch(r"#[0-9a-fA-F]{6}", info[k]))
                        for k in ("titleColor", "bodyColor", "accentColor", "defaultBg")
                    )
                    and (
                        "logoText" not in info
                        or (isinstance(info["logoText"], str) and len(info["logoText"]) <= 60)
                    ),
                    "母版设置无效",
                )
            return
        elif obj.startswith("shapes:"):
            if value:
                check(len(value) <= 350000, "图形数据过大")
                try:
                    items = json.loads(value)
                except ValueError as exc:
                    raise Problem("图形数据无效") from exc
                check(isinstance(items, list) and len(items) <= 20, "图形数量超出限制")
                for item in items:
                    check(
                        isinstance(item, dict)
                        and set(item)
                        <= {
                            "id",
                            "kind",
                            "x",
                            "y",
                            "w",
                            "h",
                            "fill",
                            "text",
                            "img",
                            "color",
                            "fontSize",
                            "rot",
                            "locked",
                            "groupId",
                            "rows",
                            "headerRow",
                        }
                        and isinstance(item.get("id"), str)
                        and re.fullmatch(r"[\w-]{1,32}", item["id"])
                        and item.get("kind")
                        in (
                            "rect",
                            "circle",
                            "arrow",
                            "star",
                            "diamond",
                            "callout",
                            "dashed",
                            "line",
                            "plus",
                            "minus",
                            "textbox",
                            "image",
                            "table",
                        )
                        and all(
                            isinstance(item.get(k), (int, float))
                            and not isinstance(item.get(k), bool)
                            and 0 <= item[k] <= 1200
                            for k in ("x", "y", "w", "h")
                        )
                        and isinstance(item.get("fill", "#446995"), str)
                        and (
                            item.get("fill", "") == ""
                            or re.fullmatch(
                                r"#[0-9a-fA-F]{6}", item.get("fill", "#446995")
                            )
                        )
                        and isinstance(item.get("color", "#ffffff"), str)
                        and re.fullmatch(
                            r"#[0-9a-fA-F]{6}", item.get("color", "#ffffff")
                        )
                        and isinstance(item.get("fontSize", 16), (int, float))
                        and not isinstance(item.get("fontSize", 16), bool)
                        and 8 <= item.get("fontSize", 16) <= 72
                        and isinstance(item.get("rot", 0), (int, float))
                        and not isinstance(item.get("rot", 0), bool)
                        and -360 <= item.get("rot", 0) <= 360
                        and isinstance(item.get("text", ""), str)
                        and len(item.get("text", "")) <= 500
                        and isinstance(item.get("locked", False), bool)
                        and (
                            "groupId" not in item
                            or (
                                isinstance(item["groupId"], str)
                                and re.fullmatch(r"[\w-]{1,32}", item["groupId"])
                            )
                        ),
                        "图形属性无效",
                    )
                    if item.get("kind") == "image":
                        img = item.get("img", "")
                        check(
                            isinstance(img, str)
                            and len(img) <= 320000
                            and re.fullmatch(
                                r"data:image/(?:png|jpeg);base64,[a-zA-Z0-9+/]+=*", img
                            ),
                            "图片格式无效",
                        )
                    if item.get("kind") == "table":
                        rows = item.get("rows")
                        check(isinstance(rows, list) and 1 <= len(rows) <= 10, "表格行数无效")
                        col_count = len(rows[0]) if isinstance(rows[0], list) else 0
                        check(1 <= col_count <= 8, "表格列数无效")
                        for row in rows:
                            check(
                                isinstance(row, list)
                                and len(row) == col_count
                                and all(
                                    isinstance(cell, str) and len(cell) <= 200
                                    for cell in row
                                ),
                                "表格单元格无效",
                            )
                        check(
                            isinstance(item.get("headerRow", True), bool),
                            "表格标题行设置无效",
                        )
                    else:
                        check(
                            "rows" not in item and "headerRow" not in item,
                            "图形属性无效",
                        )
            return
        elif obj == "theme":
            check(value in ("", "light", "blue", "dark", "warm", "green"), "主题无效")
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
            CREATE TABLE IF NOT EXISTS office_imports (
              doc TEXT, seq INTEGER, data BLOB NOT NULL, PRIMARY KEY(doc,seq));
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

    def original(self, doc, authorize, state):
        # A source package may include hidden comments and private metadata.
        # Only its uploader may receive the untouched original.
        with self.db() as db:
            team, _, current = self.load(db, doc)
            actor = authorize(db, team)
            check(
                actor.role in ("owner", "edit")
                and current["content"] == state["content"],
                "请重新导出",
            )
            row = db.execute(
                """
                SELECT i.data,e.payload FROM office_imports i JOIN office_events e
                ON e.doc=i.doc AND e.seq=i.seq
                WHERE i.doc=? AND i.seq=? AND e.actor=? AND e.stamp>=?
            """,
                (doc, state["rev"].get("body", 0), actor.id, actor.since),
            ).fetchone()
            if row:
                event = json.loads(row[1])
                if event["kind"] == "set" and event["newWord"] == state["values"].get(
                    "_word"
                ):
                    check(
                        hashlib.sha256(row[0]).hexdigest() == event["originalHash"],
                        "原件校验失败",
                    )
                    return row[0]

    def has_comment_changes(self, doc, since_seq):
        with self.db() as db:
            row = db.execute(
                """
                SELECT 1 FROM office_events
                WHERE doc=? AND seq>? AND actor!='__external__'
                  AND json_extract(payload,'$.kind') IN
                      ('comment','reply','resolve','reopen','delete_comment')
                LIMIT 1
                """,
                (doc, since_seq),
            ).fetchone()
            return row is not None

    def apply(
        self,
        doc,
        authorize,
        c: Command,
        artifact=None,
        preview=None,
        original_export=False,
    ):
        with self.db(True) as db:
            team, fmt, s = self.load(db, doc)
            u = authorize(db, team)
            check(u.role in ("owner", "edit"), "只读成员无法修改")
            fingerprint = digest(dump(c.model_dump(exclude_defaults=True)))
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

            rich = None

            def decode(data, text):
                model = (
                    word.validate(json.loads(data)) if data else word.plain(text, vals)
                )
                check(word.text_of(model) == text, "文字与结构不一致")
                return model

            if c.op.startswith("agent-") and target == "body":
                check(c.base == rev.get("body", 0), "文档已变化，请重新生成方案")
            if c.rich or c.source:
                check(
                    fmt == "docx"
                    and target == "body"
                    and c.kind in ("set", "suggest")
                    and c.rich,
                    "无效操作",
                )
                rich = decode(c.rich, value)
                if c.source:
                    check(
                        preview and preview[:3] == (c.epoch, c.base, word.encode(rich)),
                        "导入预览已变化，请重新选择文件",
                    )
                    original = preview[3]
                    sha = hashlib.sha256(original).hexdigest()
                    check(c.source.endswith(" · " + sha), "文件摘要不符")
                    db.execute(
                        "INSERT INTO office_imports VALUES(?,?,?)", (doc, seq, original)
                    )
                    e.update(source=c.source, originalHash=sha)
            extra_rev = None
            extra_comments = []
            if fmt == "docx" and c.kind in ("set", "suggest"):
                check(not target.startswith("body@"), "请刷新后使用富文本工具")
                if target == "body" and vals.get("_word"):
                    check(rich is not None, "请刷新后使用富文本编辑器")

            def record_word(model):
                previous = decode(vals.get("_word"), vals.get("body", ""))
                e.update(
                    oldWord=vals.get("_word", ""),
                    newWord=word.encode(model) if model else "",
                    formatting=word.describe(
                        previous, model or word.plain(e["after"], vals)
                    ),
                )

            def write(key, new, model=None):
                check(
                    c.source
                    or vals.get(key, "") != new
                    or (
                        key == "body"
                        and (word.encode(model) if model else "")
                        != vals.get("_word", "")
                    ),
                    "内容未改变",
                )
                e.update(target=key, before=vals.get(key, ""), after=new)
                if key == "body":
                    if model or vals.get("_word"):
                        record_word(model)
                        if model:
                            vals["_word"] = e["newWord"]
                        else:
                            vals.pop("_word", None)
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

            if c.kind == "export":
                check(
                    fmt == "docx" and artifact and c.base == s["content"],
                    "导出时正文已变化，请重试",
                )
                e.update(
                    snapshot=digest(dump(vals)),
                    artifact=artifact,
                    text=f"DOCX · r{c.base} · "
                    + ("未改动原件" if original_export else "根据协作正文生成"),
                )
            elif c.kind == "batch":
                check(
                    fmt in ("xlsx", "pptx") and c.ops and c.base == s["content"],
                    "版本已变化，请重试批量操作",
                )
                changes = []
                scratch = {"values": vals.copy()}
                for item in c.ops:
                    check(set(item) == {"target", "value"}, "批量操作格式无效")
                    k, v = item["target"], item["value"]
                    check(k != "slides" or fmt == "pptx", "位置无效")
                    validate(fmt, k, v, scratch)
                    old_v = scratch["values"].get(k, "")
                    if old_v != v:
                        changes.append({"target": k, "before": old_v, "after": v})
                        scratch["values"][k] = v
                check(changes, "内容未改变")
                for ch in changes:
                    vals[ch["target"]] = ch["after"]
                    rev[ch["target"]] = seq
                s.update(content=seq, review=None)
                e.update(
                    target=changes[0]["target"],
                    changes=changes,
                    text=c.value[:80] if c.value else f"批量修改 {len(changes)} 项",
                )
            elif c.kind in ("set", "suggest", "comment"):
                validate(
                    fmt,
                    target,
                    value if c.kind != "comment" else vals.get(target, ""),
                    s,
                )
                current = rev.get(target, 0)
                if c.kind == "set":
                    if target == "body" and s.get("trackLocked") and not c.source:
                        raise Problem("文档已锁定跟踪修订，请以建议模式提交更改")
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
                        check(not c.source, "导入前原文已变化，请重新预览")
                        if rich:
                            try:
                                rich = word.rebase(
                                    decode(old.get("newWord"), old["after"]),
                                    rich,
                                    decode(vals.get("_word"), vals.get(target, "")),
                                    merge,
                                )
                            except ValueError as exc:
                                raise Problem(
                                    "同一段内容或版式已被修改，请对照两个版本"
                                ) from exc
                            value = word.text_of(rich)
                        else:
                            value = merge(old["after"], value, vals.get(target, ""))
                        validate(fmt, target, value, s)
                    write(target, value, rich)
                    if (
                        c.source
                        and preview
                        and len(preview) >= 5
                        and preview[4]
                    ):
                        rev_model_json, ext_revs = preview[4]
                        rev_model = word.validate(json.loads(rev_model_json))
                        rev_text = word.text_of(rev_model)
                        if rev_text != value or word.encode(rev_model) != vals.get(
                            "_word"
                        ):
                            authors = "、".join(
                                dict.fromkeys(r["author"] for r in ext_revs)
                            )[:60]
                            left, right, ins_text = splice(value, rev_text)
                            extra_rev = {
                                "actor": "__external__",
                                "name": f"外部修订 · {authors}",
                                "kind": "suggest",
                                "target": "body",
                                "base": seq,
                                "ref": 0,
                                "epoch": s["epoch"],
                                "stamp": now,
                                "before": value,
                                "after": rev_text,
                                "change": {
                                    "start": left,
                                    "removed": value[left:right],
                                    "inserted": ins_text,
                                },
                                "oldWord": vals.get("_word", ""),
                                "newWord": word.encode(rev_model),
                                "formatting": word.describe(rich, rev_model),
                                "source": f"外部文档修订 · {authors}",
                                "status": "pending",
                            }
                    if c.source and preview and len(preview) >= 6 and preview[5]:
                        for item in preview[5][:200]:
                            c_text = (item.get("text") or "").strip()[:2000]
                            if not c_text:
                                continue
                            c_author = (item.get("author") or "外部作者")[:80]
                            entry = {
                                "actor": "__external__",
                                "name": f"外部批注 · {c_author}",
                                "role": "edit",
                                "kind": "comment",
                                "target": "body",
                                "base": seq,
                                "ref": 0,
                                "epoch": s["epoch"],
                                "stamp": now,
                                "text": c_text,
                                "source": f"外部文档批注 · {c_author}",
                                "resolved": bool(item.get("resolved")),
                                "replies": [
                                    {
                                        "name": (r.get("name") or "外部作者")[:80],
                                        "text": (r.get("text") or "")[:1800],
                                    }
                                    for r in (item.get("replies") or [])[:50]
                                    if (r.get("text") or "").strip()
                                ],
                            }
                            anc = item.get("anchor")
                            if (
                                anc
                                and 0 <= anc.get("start", 0) < anc.get("end", 0) <= len(value)
                            ):
                                entry["anchor"] = {
                                    "start": anc["start"],
                                    "end": anc["end"],
                                    "quote": value[anc["start"] : anc["end"]][:160],
                                }
                            extra_comments.append(entry)
                elif c.kind == "suggest":
                    check(
                        current == c.base
                        and (
                            value != vals.get(target, "")
                            or (rich and word.encode(rich) != vals.get("_word"))
                        )
                    )
                    before_val = vals.get(target, "")
                    e.update(target=target, before=before_val, after=value)
                    if target == "body":
                        left, right, ins_text = splice(before_val, value)
                        e["change"] = {
                            "start": left,
                            "removed": before_val[left:right],
                            "inserted": ins_text,
                        }
                    if rich:
                        record_word(rich)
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
            elif c.kind == "track_lock":
                check(
                    u.role == "owner" and value in ("0", "1"),
                    "仅文档所有者可锁定或解除跟踪修订",
                )
                s["trackLocked"] = value == "1"
                e.update(
                    target="body",
                    text="已锁定跟踪修订" if value == "1" else "已解除跟踪修订锁定",
                )
            elif c.kind in ("reply", "resolve", "reopen", "delete_comment"):
                t = s["threads"].get(ref)
                check(t and t["stamp"] >= u.since, "讨论不可用")
                e.update(target=t["target"])
                if c.kind == "reply":
                    check(
                        not t["resolved"] and 0 < len(value.strip()) <= 2000, "不能回复"
                    )
                    e.update(text=value)
                    t["replies"].append(e.copy())
                elif c.kind == "delete_comment":
                    e.update(
                        text=(t.get("text") or "")[:120],
                        author=t["actor"],
                        authorName=t["name"],
                    )
                    del s["threads"][ref]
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
                    write(
                        target,
                        p["after"],
                        decode(p["newWord"], p["after"]) if p.get("newWord") else None,
                    )
                p.update(status=c.kind, by=u.name)
            elif c.kind in ("undo", "redo"):
                prev = find(c.ref)
                check(
                    prev["actor"] == u.id
                    and prev["kind"]
                    in (("set", "batch", "redo") if c.kind == "undo" else ("undo",))
                    and prev["epoch"] == s["epoch"],
                    "只能撤销自己的修改" if c.kind == "undo" else "只能重做自己的撤销",
                )
                if "changes" in prev:
                    check(
                        all(ch["target"] != "slides" for ch in prev["changes"]),
                        "不能撤销新增幻灯片",
                    )
                    inv = [
                        {
                            "target": ch["target"],
                            "before": ch["after"],
                            "after": ch["before"],
                        }
                        for ch in reversed(prev["changes"])
                    ]
                    for ch in inv:
                        check(
                            rev.get(ch["target"]) == c.ref
                            and vals.get(ch["target"], "") == ch["before"],
                            "有后续修改，已保护队友的内容",
                        )
                    later_check = db.execute(
                        "SELECT json_extract(payload,'$.ref') FROM office_events WHERE doc=? AND seq>?",
                        (doc, c.ref),
                    ).fetchall()
                    check(all(r[0] != c.ref for r in later_check), "此修改已被处理")
                    for ch in inv:
                        vals[ch["target"]] = ch["after"]
                        rev[ch["target"]] = seq
                    s.update(content=seq, review=None)
                    e.update(
                        target=inv[0]["target"], changes=inv, text=prev.get("text", "")
                    )
                else:
                    target = prev["target"]
                    check(target != "slides", "不能撤销新增幻灯片")
                    restored = prev["before"]
                    rich = (
                        decode(prev["oldWord"], restored)
                        if prev.get("oldWord")
                        else None
                    )
                    same_value = vals.get(target, "") == prev["after"] and (
                        target != "body"
                        or vals.get("_word", "") == prev.get("newWord", "")
                    )
                    if rev.get(target) != c.ref:
                        rows = db.execute(
                            "SELECT payload FROM office_events WHERE doc=? AND seq>? ORDER BY seq LIMIT 101",
                            (doc, c.ref),
                        ).fetchall()
                        check(len(rows) <= 100, "请在历史中对照较早的版本")
                        later_events = [
                            row_data
                            for row_data in (json.loads(row[0]) for row in rows)
                            if row_data.get("target") == target
                            and row_data["kind"] in ("set", "accept", "undo", "redo")
                        ]
                        own_edits: list[int] = []
                        own_undone: list[int] = []
                        for later in later_events:
                            check(later.get("ref") != c.ref, "此修改已被处理")
                            if later["actor"] == u.id and later["kind"] != "accept":
                                if later["kind"] == "set":
                                    own_edits.append(later["seq"])
                                    own_undone.clear()
                                elif later["kind"] == "undo":
                                    if own_edits and own_edits[-1] == later["ref"]:
                                        own_edits.pop()
                                    else:
                                        own_undone.append(later["seq"])
                                elif later["kind"] == "redo":
                                    if own_undone and own_undone[-1] == later["ref"]:
                                        own_undone.pop()
                                    else:
                                        own_edits.append(later["seq"])
                        check(
                            any(
                                later["seq"] == rev.get(target)
                                for later in later_events
                            ),
                            "有后续批量修改，已保护队友的内容",
                        )
                        check(
                            not own_edits and not own_undone,
                            "请先撤销自己的较新修改"
                            if c.kind == "undo"
                            else "已有较新修改，无法重做",
                        )
                        if same_value and not all(
                            later["actor"] == u.id and later["kind"] != "accept"
                            for later in later_events
                        ):
                            same_value = False
                        if not same_value:
                            check(
                                target == "body",
                                "有后续修改，已保护队友的内容",
                            )
                            # Commute across non-overlapping edits on body, skipping
                            # zero-net-change spans from this member's own cancelled edits.
                            old = prev["after"]
                            old_word = prev.get("newWord", "")
                            idx = 0
                            while idx < len(later_events):
                                later = later_events[idx]
                                if later["actor"] == u.id and later["kind"] != "accept":
                                    skip_to = -1
                                    for end_idx in range(
                                        len(later_events) - 1, idx, -1
                                    ):
                                        if (
                                            all(
                                                later_events[k]["actor"] == u.id
                                                and later_events[k]["kind"] != "accept"
                                                for k in range(idx, end_idx + 1)
                                            )
                                            and later_events[end_idx]["after"] == old
                                            and later_events[end_idx].get("newWord", "")
                                            == old_word
                                        ):
                                            skip_to = end_idx
                                            break
                                    if skip_to != -1:
                                        idx = skip_to + 1
                                        continue
                                if later.get("newWord") or prev.get("newWord") or rich:
                                    try:
                                        rich = word.rebase(
                                            decode(old_word, old),
                                            rich or word.plain(restored, vals),
                                            decode(
                                                later.get("newWord"), later["after"]
                                            ),
                                            merge,
                                        )
                                    except ValueError as exc:
                                        raise Problem(
                                            "同一段内容或版式已被修改，请对照两个版本"
                                        ) from exc
                                    restored = word.text_of(rich)
                                else:
                                    restored = merge(old, restored, later["after"])
                                old = later["after"]
                                old_word = later.get("newWord", "")
                                idx += 1
                            validate(fmt, target, restored, s)
                    write(target, restored, rich)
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
            db.execute(
                "INSERT INTO office_events VALUES(?,?,?,?,?,?,?,?)",
                (doc, seq, u.id, c.op, now, fingerprint, payload, s["head"]),
            )
            if extra_rev is not None:
                rseq = s["seq"] + 1
                rev_entry = {
                    **extra_rev,
                    "seq": rseq,
                    "op": f"ext-rev-{rseq}",
                    "prev": s["head"],
                    "content": s["content"],
                }
                s["suggestions"][str(rseq)] = rev_entry
                rev_payload = dump(rev_entry)
                s.update(seq=rseq, head=digest(rev_payload))
                db.execute(
                    "INSERT INTO office_events VALUES(?,?,?,?,?,?,?,?)",
                    (
                        doc,
                        rseq,
                        "__external__",
                        rev_entry["op"],
                        now,
                        "",
                        rev_payload,
                        s["head"],
                    ),
                )
            for c_item in extra_comments:
                cseq = s["seq"] + 1
                c_entry = {
                    **c_item,
                    "seq": cseq,
                    "op": f"ext-cmt-{cseq}",
                    "prev": s["head"],
                    "content": s["content"],
                }
                s["threads"][str(cseq)] = c_entry
                c_payload = dump(c_entry)
                s.update(seq=cseq, head=digest(c_payload))
                db.execute(
                    "INSERT INTO office_events VALUES(?,?,?,?,?,?,?,?)",
                    (
                        doc,
                        cseq,
                        "__external__",
                        c_entry["op"],
                        now,
                        "",
                        c_payload,
                        s["head"],
                    ),
                )
            state = dump(s)
            check(len(state.encode()) < 2_000_000, "草稿达到容量限制")
            db.execute("UPDATE office_docs SET state=? WHERE id=?", (state, doc))
            return seq

    def verify(self, doc):
        with self.db() as db:
            _, _, s = self.load(db, doc)
            head = ""
            seq = 0
            values = {"name": "Untitled"}
            revisions = {}
            epoch = 1
            content = 0
            for n, raw, h, actor, op, stamp in db.execute(
                "SELECT seq,payload,hash,actor,op,stamp FROM office_events WHERE doc=? ORDER BY seq",
                (doc,),
            ):
                e = json.loads(raw)
                check(
                    n == seq + 1 == e["seq"] and e["prev"] == head and digest(raw) == h,
                    "历史校验失败",
                )
                if "originalHash" in e:
                    original = db.execute(
                        "SELECT data FROM office_imports WHERE doc=? AND seq=?",
                        (doc, n),
                    ).fetchone()
                    check(
                        original
                        and hashlib.sha256(original[0]).hexdigest()
                        == e["originalHash"],
                        "原件校验失败",
                    )
                check(
                    (actor, op, stamp, epoch)
                    == (e["actor"], e["op"], e["stamp"], e["epoch"]),
                    "历史索引校验失败",
                )
                if e["kind"] in ("version", "restore"):
                    backup = db.execute(
                        "SELECT body FROM office_versions WHERE doc=? AND seq=?",
                        (doc, n),
                    ).fetchone()
                    check(backup and backup[0] == dump(values), "版本备份校验失败")
                if "snapshot" in e and e["kind"] != "restore":
                    check(e["snapshot"] == digest(dump(values)), "事件快照校验失败")
                if e["kind"] in ("set", "batch", "undo", "redo", "accept"):
                    content = n
                    if "changes" in e:
                        for ch in e["changes"]:
                            revisions[ch["target"]] = n
                            check(
                                values.get(ch["target"], "") == ch["before"],
                                "差异校验失败",
                            )
                            values[ch["target"]] = ch["after"]
                    else:
                        check(
                            values.get(e["target"], "") == e["before"], "差异校验失败"
                        )
                        values[e["target"]] = e["after"]
                        revisions[e["target"]] = n
                        if "newWord" in e:
                            check(
                                values.get("_word", "") == e["oldWord"], "格式校验失败"
                            )
                            if e["newWord"]:
                                values["_word"] = e["newWord"]
                            else:
                                values.pop("_word", None)
                if e["kind"] == "restore":
                    raw = db.execute(
                        "SELECT body FROM office_versions WHERE doc=? AND seq=?",
                        (doc, e["ref"]),
                    ).fetchone()[0]
                    check(digest(raw) == e["snapshot"], "快照校验失败")
                    values = json.loads(raw)
                    revisions = {k: n for k in values}
                    content = n
                    epoch += 1
                check(content == e["content"], "内容版本不符")
                head, seq = h, n
            check(
                (head, seq) == (s["head"], s["seq"])
                and (values, revisions, epoch, content)
                == (s["values"], s["rev"], s["epoch"], s["content"]),
                "内容校验失败",
            )
            return seq
