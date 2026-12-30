"""Run from the Homepage backend with this repository and tests/ on PYTHONPATH."""

import pytest
from starlette.websockets import WebSocketDisconnect
from test_accounts import site  # noqa: F401
from test_content import server  # noqa: F401
from test_docs import connect
from test_images import user_id
from test_teams import MEMBER, READER, create_team, invite, people  # noqa: F401

from office.web import install_homepage


def test_handoff(people):  # noqa: F811
    app, settings, (owner, oh), (member, mh), (viewer, vh) = people
    settings.core_office = True
    install_homepage(app)
    team = create_team(owner, oh)
    assert team["core_office"]
    tid = team["id"]
    path = f"/api/teams/{tid}/office"
    assert member.get(path).status_code == 404
    invite(owner, oh, team, MEMBER)
    invite(owner, oh, team, READER, "view")
    assert viewer.post(path, headers=vh, json={"format": "docx"}).status_code == 403
    assert owner.post(path, json={"format": "docx"}).status_code in (400, 403)
    doc = owner.post(path, headers=oh, json={"format": "docx"}).json()["id"]
    assert member.get(path).json()[0]["id"] == doc
    assert member.get("/office/" + doc).status_code == 200
    assert member.get("/office-static/core-office-source.zip").status_code == 200
    endpoint = "/api/office/ws/" + doc
    uid = user_id(member, mh)
    with connect(member, endpoint) as socket:
        assert socket.receive_json()["actor"]["id"] == uid
        socket.send_json(
            {"kind": "set", "target": "body", "value": "联合验收", "op": "integration"}
        )
        for _ in range(5):
            if socket.receive_json()["type"] == "ack":
                break
        with connect(viewer, endpoint + "?as=owner") as vs:
            data = vs.receive_json()
            assert data["actor"]["role"] == "view" and not data["events"]
            assert data["state"]["values"]["body"] == "联合验收"
        result = owner.post(f"/api/teams/{tid}/members/{uid}/remove", headers=oh)
        assert result.status_code == 200
        socket.send_json(
            {
                "kind": "set",
                "target": "body",
                "value": "越权",
                "op": "rejected1",
                "base": 1,
            }
        )
        with pytest.raises(WebSocketDisconnect):
            while True:
                socket.receive_json()
    with connect(owner, endpoint) as check:
        assert check.receive_json()["state"]["seq"] == 1
    assert owner.delete("/api/teams/" + tid, headers=oh).status_code == 200
    import sqlite3

    with sqlite3.connect(settings.db_path) as db:
        assert not db.execute(
            "SELECT * FROM office_events WHERE doc=?", (doc,)
        ).fetchone()
