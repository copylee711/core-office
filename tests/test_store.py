import json
import uuid
from concurrent.futures import ThreadPoolExecutor

import pytest
from fastapi.testclient import TestClient
from starlette.websockets import WebSocketDisconnect

from office.demo import actors, create
from office.store import Command, Problem, Store


@pytest.fixture
def book(tmp_path):
    s = Store(tmp_path / "test.db")
    s.create("demo", "docx", actors["owner"], "docx")
    return s


def op(s, who="owner", kind="set", **kw):
    return s.apply(
        "docx",
        lambda db, t: actors[who],
        Command.model_validate(
            {"op": uuid.uuid4().hex, "kind": kind, "target": "body", **kw}
        ),
    )


def read(s, who="owner"):
    return s.read("docx", lambda db, t: actors[who])


def test_concurrent(book):
    with ThreadPoolExecutor(2) as p:
        seq = list(p.map(lambda w: op(book, w, value=w), ["owner", "edit"]))
    assert sorted(seq) == [1, 2]
    reopened = Store(book.path)
    assert reopened.verify("docx") == 2
    assert read(reopened)["state"]["values"]["body"] in ("editowner", "owneredit")
    op(book, "edit" if seq[1] == 1 else "owner", "undo", ref=1)
    assert read(book)["state"]["values"]["body"] == ("owner" if seq[1] == 1 else "edit")


def test_shifted_comment_and_overlapping_undo(book):
    op(book, value="标价 🪙3500")
    op(book, kind="comment", base=1, start=4, end=8, value="含税吗")
    op(book, "edit", base=1, value="示例：标价 🪙3500")
    anchor = read(book)["state"]["threads"]["2"]["anchor"]
    assert anchor == {"start": 7, "end": 11, "quote": "3500"}
    op(book, "edit", base=3, value="示例：标价 🪙3710")
    assert read(book)["state"]["threads"]["2"]["anchor"]["lost"]
    with pytest.raises(Problem):
        op(book, kind="undo", ref=1)


def test_pagination(book):
    for i in range(45):
        op(book, value=str(i), base=i)
    assert len(read(book)["events"]) == 40
    assert [
        e["seq"]
        for e in book.read("docx", lambda *_: actors["owner"], before=6)["events"]
    ] == [5, 4, 3, 2, 1]


def test_retry_and_revocation(book):
    assert (
        op(book, value="甲", op="same-op1") == op(book, value="甲", op="same-op1") == 1
    )
    with pytest.raises(Problem):
        op(book, value="乙", op="same-op1")
    with pytest.raises(Problem):
        op(book, "view", value="只读")
    op(book, kind="comment", value="批注", base=1)
    assert not read(book, "view")["events"]
    assert "threads" not in read(book, "view")["state"]


def test_review_and_restore(book):
    op(book, value="方案")
    op(book, "edit", "suggest", value="方案二", base=1)
    with pytest.raises(Problem):
        op(book, "edit", "accept", ref=2)
    op(book, kind="accept", ref=2)
    assert read(book)["events"][0]["author"] == "edit"
    with pytest.raises(Problem):
        op(book, kind="accept", ref=2)
    op(book, kind="version", base=3, value="终稿")
    op(book, kind="submit", base=3)
    with pytest.raises(Problem):
        op(book, kind="approve", ref=5, base=3)
    op(book, "edit", "approve", ref=5, base=3)
    op(book, value="新草稿", base=3)
    assert read(book)["state"]["review"] is None
    op(book, kind="restore", ref=4, base=7, value="回到终稿")
    assert read(book)["state"]["values"]["body"] == "方案二"
    with pytest.raises(Problem):
        op(book, value="旧客户端")
    assert book.verify("docx") == 8


def test_conflict_and_integrity(book):
    op(book, value="设备 500 元")
    op(book, "edit", base=1, value="设备 600 元")
    with pytest.raises(Problem):
        op(book, base=1, value="设备 700 元")
    op(book, base=1, value="设备 500 元含税")
    assert read(book)["state"]["values"]["body"] == "设备 600 元含税"
    with book.db(True) as db:
        db.execute("DELETE FROM office_events WHERE seq=2")
    with pytest.raises(Problem):
        book.verify("docx")


def test_invalid_identity_and_atomic_failure(book):
    from pydantic import ValidationError

    with pytest.raises(ValidationError):
        op(book, actor="edit", value="冒名")
    from sqlite3 import IntegrityError

    with book.db(True) as db:
        db.execute("""CREATE TRIGGER fail_save BEFORE UPDATE ON office_docs
        BEGIN SELECT RAISE(ABORT, 'simulate disk failure'); END""")
    with pytest.raises(IntegrityError):
        op(book, value="不应提交")
    assert book.verify("docx") == 0
    assert read(book)["events"] == []


def test_ws(tmp_path):
    client = TestClient(create(tmp_path / "ws.db"))
    path = "/api/office/ws/docx"
    with pytest.raises(WebSocketDisconnect), client.websocket_connect(path) as bad:
        bad.receive_json()
    with client.websocket_connect(path, headers={"origin": "http://testserver"}) as a:
        assert a.receive_json()["actor"]["role"] == "owner"
        a.send_json(
            {"kind": "set", "target": "body", "value": "hello", "op": "unique-01"}
        )
        for _ in range(5):
            r = a.receive_json()
            if r["type"] == "ack":
                break
        assert r["seq"] == 1


def test_xlsx_and_pptx_extended_styles(tmp_path):
    s = Store(tmp_path / "ext.db")
    s.create("demo", "xlsx", actors["owner"], "xlsx")
    s.create("demo", "pptx", actors["owner"], "pptx")

    def auth(db, t):
        return actors["owner"]

    for target, val in [
        ("A1@valign", "top"),
        ("A1@wrap", "1"),
        ("A1@border", "1"),
        ("A1@numfmt", "currency"),
        ("A1@span", "2x2"),
    ]:
        s.apply(
            "xlsx",
            auth,
            Command(op=uuid.uuid4().hex, kind="set", target=target, value=val),
        )
    with pytest.raises(Problem):
        s.apply(
            "xlsx",
            auth,
            Command(op=uuid.uuid4().hex, kind="set", target="A1@numfmt", value="bogus"),
        )
    with pytest.raises(Problem):
        s.apply(
            "xlsx",
            auth,
            Command(op=uuid.uuid4().hex, kind="set", target="A1@span", value="0x2"),
        )

    shape_json = '[{"id":"s1","kind":"rect","x":120,"y":120,"w":150,"h":90,"fill":"#446995","text":"框"}]'
    for target, val in [
        ("theme", "blue"),
        ("layout:1", "two"),
        ("extra:1", "右栏正文"),
        ("transition:1", "fade"),
        ("anim:1", "riseUp"),
        ("shapes:1", shape_json),
    ]:
        s.apply(
            "pptx",
            auth,
            Command(op=uuid.uuid4().hex, kind="set", target=target, value=val),
        )
    with pytest.raises(Problem):
        s.apply(
            "pptx",
            auth,
            Command(
                op=uuid.uuid4().hex, kind="set", target="layout:1", value="invalid"
            ),
        )
    with pytest.raises(Problem):
        s.apply(
            "pptx",
            auth,
            Command(op=uuid.uuid4().hex, kind="set", target="theme", value="neon"),
        )
    with pytest.raises(Problem):
        s.apply(
            "pptx",
            auth,
            Command(
                op=uuid.uuid4().hex,
                kind="set",
                target="shapes:1",
                value='[{"id":"x","kind":"script","x":0,"y":0,"w":10,"h":10,"fill":"#000000","text":""}]',
            ),
        )
    assert s.verify("xlsx") == 5
    assert s.verify("pptx") == 6

    # Atomic batch transaction + 1-step undo/redo + multi-sheet & slideOrder validation.
    b_seq = s.apply(
        "xlsx",
        auth,
        Command(
            op=uuid.uuid4().hex,
            kind="batch",
            base=5,
            value="批量填充",
            ops=[
                {
                    "target": "sheets",
                    "value": '[{"id":"s1","name":"Sheet1"},{"id":"s2","name":"明细"}]',
                },
                {"target": "s2!A1", "value": "100"},
                {"target": "colW:A", "value": "120"},
            ],
        ),
    )
    assert b_seq == 6
    assert s.read("xlsx", auth)["state"]["values"]["s2!A1"] == "100"
    u_seq = s.apply("xlsx", auth, Command(op=uuid.uuid4().hex, kind="undo", ref=b_seq))
    assert s.read("xlsx", auth)["state"]["values"]["s2!A1"] == ""
    s.apply("xlsx", auth, Command(op=uuid.uuid4().hex, kind="redo", ref=u_seq))
    assert s.read("xlsx", auth)["state"]["values"]["s2!A1"] == "100"
    assert s.verify("xlsx") == 8

    s.apply(
        "pptx",
        auth,
        Command(op=uuid.uuid4().hex, kind="set", target="slides", value="2", base=0),
    )
    s.apply(
        "pptx",
        auth,
        Command(
            op=uuid.uuid4().hex, kind="set", target="slideOrder", value="[2,1]", base=0
        ),
    )
    s.apply(
        "pptx",
        auth,
        Command(op=uuid.uuid4().hex, kind="set", target="hidden:1", value="1", base=0),
    )
    s.apply(
        "pptx",
        auth,
        Command(op=uuid.uuid4().hex, kind="set", target="bg:1", value="grad1", base=0),
    )
    s.apply(
        "pptx",
        auth,
        Command(
            op=uuid.uuid4().hex,
            kind="set",
            target="footer",
            value='{"text":"机密","showNum":true,"hideTitle":false}',
            base=0,
        ),
    )
    assert s.verify("pptx") == 11


@pytest.mark.parametrize(
    "statement",
    [
        "UPDATE office_events SET actor='another' WHERE seq=1",
        "UPDATE office_docs SET state=json_set(state,'$.rev.body',99)",
        "UPDATE office_versions SET body='{}'",
    ],
)
def test_trace_index_and_snapshots(book, statement):
    op(book, value="正文")
    op(book, kind="version", base=1, value="第一版")
    assert book.verify("docx") == 2
    with book.db(True) as db:
        db.execute(statement)
    with pytest.raises(Problem):
        book.verify("docx")


def test_batch_undo_checks_every_revision(tmp_path):
    store = Store(tmp_path / "batch.db")
    store.create("demo", "xlsx", actors["owner"], "xlsx")

    def apply(role, **opts):
        return store.apply(
            "xlsx", lambda *_: actors[role], Command(op=uuid.uuid4().hex, **opts)
        )

    seq = apply(
        "owner",
        kind="batch",
        ops=[{"target": "A1", "value": "a"}, {"target": "B1", "value": "b"}],
    )
    other = apply("edit", kind="set", target="B1", value="c", base=seq)
    apply("edit", kind="set", target="B1", value="b", base=other)
    with pytest.raises(Problem):
        apply("owner", kind="undo", ref=seq)
    assert store.verify("xlsx") == 3


def test_excel_cf_and_ppt_shape_rot_validation(tmp_path):
    store = Store(tmp_path / "extra.db")
    store.create("demo", "xlsx", actors["owner"], "xlsx")
    store.create("demo", "pptx", actors["owner"], "pptx")

    def apply(doc, **opts):
        return store.apply(
            doc, lambda *_: actors["owner"], Command(op=uuid.uuid4().hex, **opts)
        )

    cf_valid = json.dumps(
        [{"id": "r1", "sheet": "s1", "col": "A", "kind": "gt", "threshold": 10, "color": "#ffe082"}]
    )
    apply("xlsx", kind="set", target="cf", value=cf_valid)
    assert store.read("xlsx", lambda *_: actors["owner"])["state"]["values"]["cf"] == cf_valid

    with pytest.raises(Problem):
        apply(
            "xlsx",
            kind="set",
            target="cf",
            value=json.dumps([{"id": "r2", "sheet": "s1", "col": "A", "kind": "bad", "threshold": 1, "color": "#ffffff"}]),
        )

    shape_valid = json.dumps(
        [{"id": "s1", "kind": "rect", "x": 10, "y": 10, "w": 120, "h": 60, "fill": "#446995", "text": "Hi", "rot": 90}]
    )
    apply("pptx", kind="set", target="shapes:1", value=shape_valid)
    assert store.read("pptx", lambda *_: actors["owner"])["state"]["values"]["shapes:1"] == shape_valid

    with pytest.raises(Problem):
        apply(
            "pptx",
            kind="set",
            target="shapes:1",
            value=json.dumps(
                [{"id": "s2", "kind": "rect", "x": 10, "y": 10, "w": 120, "h": 60, "fill": "#446995", "text": "", "rot": 999}]
            ),
        )


def test_comment_delete_permissions_and_docx_import_comments(book):
    import hashlib
    import time

    from office import docx_io
    from office import word as word_mod
    from office.store import Actor

    op(book, value="第一段测试批注删除与导入。")
    body_rev = read(book)["state"]["rev"]["body"]

    c1 = op(
        book,
        kind="comment",
        value="需要修改第一句",
        base=body_rev,
        start=0,
        end=3,
    )
    c2 = op(
        book,
        kind="comment",
        value="已确认无误",
        base=body_rev,
        start=3,
        end=7,
    )
    op(book, kind="resolve", ref=c2)

    # Readonly viewer cannot delete comments.
    with pytest.raises(Problem):
        op(book, "view", kind="delete_comment", ref=c1)

    # Newly joined member (since > comment stamp) cannot delete pre-join comments.
    late = Actor("late", "新人", "edit", since=time.time() + 60)
    with pytest.raises(Problem):
        book.apply(
            "docx",
            lambda *_: late,
            Command(op=uuid.uuid4().hex, kind="delete_comment", ref=c1),
        )

    # Editor deletes resolved comment c2; audit event recorded and hash chain verifies.
    op(book, "edit", kind="delete_comment", ref=c2)
    snap = read(book)
    assert str(c2) not in snap["state"]["threads"]
    assert str(c1) in snap["state"]["threads"]
    assert any(
        ev["kind"] == "delete_comment" and ev["ref"] == c2 for ev in snap["events"]
    )
    assert book.has_comment_changes("docx", body_rev) is True
    book.verify("docx")

    # Import DOCX carrying native word/comments.xml creates __external__ threads.
    src_model = {
        "page": word_mod.PAGE.copy(),
        "blocks": [{"runs": [{"t": "外部导入文档正文段落"}]}],
    }
    raw_docx = docx_io.write_docx(
        src_model,
        comments=[
            {
                "name": "外部审稿人",
                "text": "请核对导入段落",
                "anchor": {"start": 0, "end": 4, "quote": "外部导入"},
                "resolved": False,
                "replies": [{"name": "作者", "text": "收到"}],
            }
        ],
    )
    ext_comments = []
    parsed_model, warnings, _, _ = docx_io.read_docx_with_revisions(
        raw_docx, ext_comments
    )
    assert len(ext_comments) == 1
    assert any("外部批注" in w for w in warnings)
    sha = hashlib.sha256(raw_docx).hexdigest()
    cur_snap = read(book)["state"]
    preview = (
        cur_snap["epoch"],
        cur_snap["rev"].get("body", 0),
        word_mod.encode(parsed_model),
        raw_docx,
        None,
        ext_comments,
    )
    book.apply(
        "docx",
        lambda *_: actors["owner"],
        Command(
            op=uuid.uuid4().hex,
            kind="set",
            target="body",
            value=word_mod.text_of(parsed_model),
            rich=word_mod.encode(parsed_model),
            source=f"sample.docx · {sha}",
            base=cur_snap["rev"].get("body", 0),
            epoch=cur_snap["epoch"],
        ),
        preview=preview,
    )
    after = read(book)
    ext_threads = [
        t for t in after["state"]["threads"].values() if t["actor"] == "__external__"
    ]
    assert len(ext_threads) == 1
    assert ext_threads[0]["text"] == "请核对导入段落"
    assert ext_threads[0]["anchor"]["quote"] == "外部导入"
    assert ext_threads[0]["replies"] == [{"name": "作者", "text": "收到"}]
    assert book.has_comment_changes("docx", after["state"]["rev"]["body"]) is False
    book.verify("docx")


def test_track_lock_enforces_suggest_mode_server_side(book):
    op(book, value="初始正文内容")
    rev = read(book)["state"]["rev"]["body"]

    # Non-owner cannot lock tracking.
    with pytest.raises(Problem):
        op(book, "edit", kind="track_lock", value="1")

    # Owner locks tracking -> direct set on body is blocked server-side for everyone.
    op(book, "owner", kind="track_lock", value="1")
    assert read(book)["state"]["trackLocked"] is True
    with pytest.raises(Problem):
        op(book, "edit", kind="set", value="绕过跟踪直接修改", base=rev)
    with pytest.raises(Problem):
        op(book, "owner", kind="set", value="所有者也不能绕过锁定直接修改", base=rev)

    # Suggestions still work while tracking is locked.
    s_seq = op(book, "edit", kind="suggest", value="初始正文内容（建议新增）", base=rev)
    assert str(s_seq) in read(book)["state"]["suggestions"]

    # Non-owner cannot unlock tracking; owner unlocks and direct edit resumes.
    with pytest.raises(Problem):
        op(book, "edit", kind="track_lock", value="0")
    op(book, "owner", kind="track_lock", value="0")
    assert read(book)["state"]["trackLocked"] is False
    op(book, "edit", kind="set", value="解锁后恢复直接编辑", base=rev)
    assert read(book)["state"]["values"]["body"] == "解锁后恢复直接编辑"
    book.verify("docx")


def test_excel_dv_charts_names_and_ppt_table_master_validation(tmp_path):
    store = Store(tmp_path / "office_new.db")
    store.create("demo", "xlsx", actors["owner"], "xlsx")
    store.create("demo", "pptx", actors["owner"], "pptx")

    def apply(doc, **opts):
        return store.apply(
            doc, lambda *_: actors["owner"], Command(op=uuid.uuid4().hex, **opts)
        )

    # Excel X25 dv
    dv_valid = json.dumps(
        [
            {"id": "dv1", "sheet": "s1", "range": "C2:C10", "kind": "list", "options": ["待办", "已完成"]},
            {"id": "dv2", "sheet": "s1", "range": "D2", "kind": "number", "min": 1, "max": 100, "prompt": "1-100"},
        ]
    )
    apply("xlsx", kind="set", target="dv", value=dv_valid)
    assert store.read("xlsx", lambda *_: actors["owner"])["state"]["values"]["dv"] == dv_valid
    for bad_dv in (
        json.dumps([{"id": "dv_bad", "sheet": "s1", "range": "C2", "kind": "list", "options": []}]),
        json.dumps([{"id": "dv_bad", "sheet": "s1", "range": "C2", "kind": "number", "min": 10, "max": 5}]),
        json.dumps([{"id": "dv_bad", "sheet": "s1", "range": "C2", "kind": "number", "min": True}]),
        json.dumps([{"id": "dv_bad", "sheet": "s1", "range": "BAD!", "kind": "length", "max": 10}]),
    ):
        with pytest.raises(Problem):
            apply("xlsx", kind="set", target="dv", value=bad_dv)

    # Excel X27 charts
    ch_valid = json.dumps(
        [{"id": "ch1", "sheet": "s1", "type": "pie", "title": "费用占比", "range": "A2:B3", "w": 320, "h": 220}]
    )
    apply("xlsx", kind="set", target="charts", value=ch_valid)
    assert store.read("xlsx", lambda *_: actors["owner"])["state"]["values"]["charts"] == ch_valid
    with pytest.raises(Problem):
        apply(
            "xlsx",
            kind="set",
            target="charts",
            value=json.dumps([{"id": "ch2", "sheet": "s1", "type": "radar", "title": "x", "range": "A1:B2"}]),
        )

    # Excel X20 names
    nm_valid = json.dumps({"Items": "Sheet1!B2:B3", "TaxRate": "0.13"})
    apply("xlsx", kind="set", target="names", value=nm_valid)
    assert store.read("xlsx", lambda *_: actors["owner"])["state"]["values"]["names"] == nm_valid
    with pytest.raises(Problem):
        apply("xlsx", kind="set", target="names", value=json.dumps({"1BadName": "A1"}))

    # PPT P13 table & P25 master
    tbl_valid = json.dumps(
        [
            {
                "id": "t1",
                "kind": "table",
                "x": 120,
                "y": 150,
                "w": 460,
                "h": 160,
                "fill": "#446995",
                "color": "#1f2937",
                "fontSize": 14,
                "text": "",
                "headerRow": True,
                "rows": [["指标", "数值"], ["营收", "120"]],
            }
        ]
    )
    apply("pptx", kind="set", target="shapes:1", value=tbl_valid)
    assert store.read("pptx", lambda *_: actors["owner"])["state"]["values"]["shapes:1"] == tbl_valid
    for bad_shape in (
        json.dumps([{"id": "t2", "kind": "table", "x": 10, "y": 10, "w": 200, "h": 100, "fill": "#446995", "text": "", "rows": []}]),
        json.dumps([{"id": "t3", "kind": "table", "x": 10, "y": 10, "w": 200, "h": 100, "fill": "#446995", "text": "", "rows": [["a", "b"], ["c"]]}]),
        json.dumps([{"id": "r1", "kind": "rect", "x": 10, "y": 10, "w": 100, "h": 60, "fill": "#446995", "text": "", "rows": [["a"]]}]),
    ):
        with pytest.raises(Problem):
            apply("pptx", kind="set", target="shapes:1", value=bad_shape)

    master_valid = json.dumps(
        {"titleFont": "微软雅黑", "titleColor": "#1d4ed8", "accentColor": "#446995", "logoText": "核心办公"}
    )
    apply("pptx", kind="set", target="master", value=master_valid)
    assert store.read("pptx", lambda *_: actors["owner"])["state"]["values"]["master"] == master_valid
    with pytest.raises(Problem):
        apply("pptx", kind="set", target="master", value=json.dumps({"titleColor": "javascript:alert(1)"}))
    assert store.verify("xlsx") == 3
    assert store.verify("pptx") == 2


def test_agent_requires_fresh_document(book):
    op(book, value="one")
    op(book, "edit", base=1, value="one two")
    with pytest.raises(Problem, match="重新生成"):
        op(book, op="agent-expired", base=1, value="zero one")
    assert read(book)["state"]["values"]["body"] == "one two"
    assert op(book, op="agent-fresh", base=2, value="zero one two") == 3
    assert op(book, op="agent-fresh", base=2, value="zero one two") == 3
    op(book, kind="undo", ref=3)
    assert read(book)["state"]["values"]["body"] == "one two"
