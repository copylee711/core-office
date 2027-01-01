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


@pytest.mark.parametrize("fmt", ["docx", "xlsx", "pptx"])
def test_drive(people, fmt):  # noqa: F811
    from test_drive import put_file
    from test_teams import put_team

    from office import word
    from office.cloud_files import export_file, import_file

    app, settings, (owner, oh), (member, _mh), (viewer, vh) = people
    settings.core_office = True
    install_homepage(app)
    from io import BytesIO

    from PIL import Image

    png = BytesIO()
    Image.new("RGB", (32, 32), "red").save(png, "PNG")
    avatar = owner.post(
        "/api/account/avatar",
        content=png.getvalue(),
        headers={**oh, "Content-Type": "image/png"},
    ).json()["avatar"]
    vals = {
        "body": "示例",
        "A1": "示例",
        "sheets": '[{"id":"s1","name":"Sheet1"}]',
        "slides": "1",
        "title:1": "示例",
    }
    blob = export_file(vals, fmt)
    path = "/sample." + fmt
    put_file(owner, oh, path, blob, part=len(blob))
    url = "/api/drive/office"
    assert owner.post(url, json={"path": path}).status_code == 403
    res = owner.post(url, json={"path": path}, headers=oh)
    assert res.status_code == 200, res.text
    key = res.json()["id"]
    endpoint = "/api/office/ws/" + key
    with connect(owner, endpoint) as ws:
        initial = ws.receive_json()
        assert initial["actor"]["role"] == "owner"
        assert initial["members"][0]["avatar"] == avatar and avatar
        field = {"docx": "body", "xlsx": "A1", "pptx": "title:1"}[fmt]
        assert initial["state"]["values"][field] == "示例"
        ws.send_json(
            {
                "epoch": 1,
                "kind": "set",
                "target": field,
                "value": "修改后",
                "op": "updatefile",
                **(
                    {"rich": word.encode(word.plain("修改后"))} if fmt == "docx" else {}
                ),
                "base": 0,
            }
        )
        msg = ws.receive_json()
        while msg["type"] in ("sync", "presence"):
            msg = ws.receive_json()
        assert msg["type"] == "ack", msg
    with connect(member, endpoint) as ws, pytest.raises(WebSocketDisconnect):
        ws.receive_json()
    assert owner.post(url, json={"path": path}, headers=oh).json()["id"] == key
    api = "/api/office/drive/" + key
    assert (
        owner.post(api, headers=oh, json={"action": "copy", "seq": 0}).status_code
        == 409
    )
    res = owner.post(api, headers=oh, json={"action": "copy", "seq": 1})
    assert res.status_code == 200, res.text
    saved = owner.get(
        "/api/drive/download", params={"path": "/" + res.json()["name"]}
    ).content
    assert import_file(saved, fmt)[0][field] == "修改后"
    assert owner.get("/api/drive/download", params={"path": path}).content == blob
    team = create_team(owner, oh)
    invite(owner, oh, team, READER, "view")
    put_team(owner, oh, team["id"], path, blob)
    doc = viewer.post(
        url + "?team=" + team["id"], json={"path": path}, headers=vh
    ).json()["id"]
    with connect(viewer, "/api/office/ws/" + doc) as ws:
        assert ws.receive_json()["actor"]["role"] == "view"
    assert (
        viewer.post(
            "/api/office/drive/" + doc, headers=vh, json={"action": "copy", "seq": 0}
        ).status_code
        == 403
    )
    assert owner.post(api, headers=oh, json={"action": "discard"}).status_code == 200
    assert owner.post(api, headers=oh, json={"action": "info"}).status_code == 404


def test_large_drive_preview(people):  # noqa: F811
    from io import BytesIO

    from openpyxl import Workbook
    from test_drive import put_file

    app, settings, (owner, oh), *_ = people
    settings.core_office = True
    install_homepage(app)
    book = Workbook()
    book.active["AA5123"] = "最后一行"
    hidden = book.create_sheet("hidden")
    hidden.sheet_state = "hidden"
    hidden["A1"] = "隐藏"
    stream = BytesIO()
    book.save(stream)
    data = stream.getvalue()
    put_file(owner, oh, "/large.xlsx", data, part=len(data))
    response = owner.post("/api/drive/office", json={"path": "/large.xlsx"}, headers=oh)
    assert response.json() == {
        "preview": [
            {"name": "Sheet", "width": 27, "rows": [[5123, {"27": "最后一行"}]]}
        ]
    }
