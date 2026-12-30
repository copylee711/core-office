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
