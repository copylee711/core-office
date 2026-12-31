import json
import uuid
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from fastapi import FastAPI
from fastapi.testclient import TestClient
from PIL import Image, ImageDraw
from starlette.websockets import WebSocketDisconnect

from office import word
from office.demo import actors
from office.docx_io import read_docx, write_docx
from office.store import Command, Problem, Store, check
from office.web import mount


def example():
    source = Document()
    source.sections[0].page_width = Pt(595.5)
    source.sections[0].page_height = Pt(842.25)
    source.add_heading("项目例会纪要", 1)
    p = source.add_paragraph()
    p.add_run("本周预算由 ")
    r = p.add_run("3,500 元")
    r.bold = True
    r.font.name = "宋体"
    r.font.color.rgb = RGBColor(14, 92, 158)
    r.font.size = Pt(14)
    p.add_run(" 调整至 3,710 元，等待复核。").underline = True
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.first_line_indent = Pt(21)
    source.add_paragraph("确认设备清单", style="List Bullet")
    source.add_paragraph("核对发票与报价", style="List Bullet")
    source.add_heading("分项支出", 2)
    table = source.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    for row, texts in enumerate(
        [
            ["项目", "金额", "状态"],
            ["传感器", "2,000", "已确认"],
            ["材料", "1,710", "待复核"],
        ]
    ):
        for col, text in enumerate(texts):
            cell = table.cell(row, col)
            cell.text = text
            if col == 1:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    buf = BytesIO()
    image = Image.new("RGB", (440, 130), "#f1f4fa")
    draw = ImageDraw.Draw(image)
    for i, x in enumerate([110, 185, 225, 254, 290, 360]):
        draw.rectangle([10, 10 + 18 * i, x, 20 + 18 * i], fill="#446995")
    image.save(buf, "PNG")
    buf.seek(0)
    source.add_picture(buf, width=Pt(290))
    p = source.add_heading("下一步计划", 1)
    p.paragraph_format.page_break_before = True
    source.add_paragraph("负责人复核后归档。", style="List Number")
    source.add_paragraph("同步采购进度。", style="List Number")
    output = BytesIO()
    source.save(output)
    return output.getvalue()


def test_native_roundtrip():
    model, warnings = read_docx(example())
    assert not warnings
    assert model["blocks"][1]["runs"][1]["bold"] == "1"
    assert model["blocks"][1]["runs"][1]["color"] == "#0E5C9E"
    data = write_docx(model)
    assert ZipFile(BytesIO(data)).testzip() is None
    native = Document(BytesIO(data))
    assert len(native.inline_shapes) == 1 and len(native.tables) == 1
    assert native.tables[0].cell(2, 2).text == "待复核"
    assert native.paragraphs[0].style.name == "Heading 1"
    assert native.paragraphs[-3].paragraph_format.page_break_before
    assert native.paragraphs[1].runs[1].font.size.pt == 14
    assert native.paragraphs[1].runs[2].underline
    assert native.paragraphs[1].paragraph_format.first_line_indent.pt == 21
    assert (
        native.tables[0].cell(1, 1).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
    )
    again, _ = read_docx(data)
    assert again == model


def test_docx_compatibility_edge_cases():
    doc = Document()
    p = doc.add_paragraph()
    run = p.add_run("分数字号")
    run.font.size = Pt(11.25)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "FFF28A")
    run._r.get_or_add_rPr().append(shd)
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "A"
    tbl.cell(0, 1).text = "B"
    tbl.cell(1, 0).text = "C"
    tbl.cell(1, 1).text = "D"
    # Word/WPS frequently emit gridSpan=1 on unmerged cells.
    tc_pr = tbl.cell(0, 0)._tc.get_or_add_tcPr()
    span1 = OxmlElement("w:gridSpan")
    span1.set(qn("w:val"), "1")
    tc_pr.append(span1)
    buf = BytesIO()
    doc.save(buf)
    model, warnings = read_docx(buf.getvalue())
    assert not warnings
    assert model["blocks"][0]["runs"][0]["t"] == "分数字号"
    assert model["blocks"][0]["runs"][0]["size"] == "11"
    assert model["blocks"][0]["runs"][0]["fill"] == "#FFF28A"
    exported = write_docx(model)
    re_doc = Document(BytesIO(exported))
    shd_vals = re_doc.paragraphs[0].runs[0]._r.xpath("./w:rPr/w:shd/@w:val")
    assert shd_vals == ["clear"]

    # Paragraph shading, borders (bottom/box/left), and Quote style roundtrip cleanly.
    styled = {
        "page": word.PAGE.copy(),
        "blocks": [
            {"style": "quote", "runs": [{"t": "引用段落"}]},
            {"shading": "#E8F1FB", "border": "box", "runs": [{"t": "带底纹与外框"}]},
            {"border": "bottom", "runs": [{"t": "下边框分隔"}]},
            {"border": "left", "runs": [{"t": "左侧强调线"}]},
        ],
    }
    styled_docx = write_docx(styled)
    re_styled, styled_warnings = read_docx(styled_docx)
    assert not styled_warnings
    assert re_styled == styled

    # Hyperlink, header, footer, pageNum, and watermark roundtrip + unsafe scheme rejection.
    linked = {
        "page": {
            **word.PAGE,
            "header": "项目周报",
            "footer": "内部资料",
            "pageNum": "bottom-right",
            "watermark": "草稿",
        },
        "blocks": [
            {
                "runs": [
                    {
                        "t": "查看详情",
                        "link": "https://example.com/spec",
                        "underline": "1",
                        "color": "#1155CC",
                    }
                ]
            },
        ],
    }
    linked_docx = write_docx(linked)
    re_linked, _ = read_docx(linked_docx)
    assert re_linked["blocks"][0]["runs"][0]["link"] == "https://example.com/spec"
    assert re_linked["page"]["header"] == "项目周报"
    assert re_linked["page"]["footer"] == "内部资料"
    assert re_linked["page"]["pageNum"] == "bottom-right"
    bad_link = deepcopy(linked)
    bad_link["blocks"][0]["runs"][0]["link"] = "javascript:alert(1)"
    with pytest.raises(ValueError):
        word.validate(bad_link)

    # Horizontal merges must round-trip without duplicated text.
    tbl.cell(0, 0).merge(tbl.cell(0, 1))
    merged_buf = BytesIO()
    doc.save(merged_buf)
    merged, _ = read_docx(merged_buf.getvalue())
    assert any(b.get("span") == "2" for b in merged["blocks"])
    roundtrip, _ = read_docx(write_docx(merged))
    assert any(b.get("span") == "2" for b in roundtrip["blocks"])

    # Empty document imports safely as one blank paragraph.
    empty = Document()
    empty._body.clear_content()
    empty_buf = BytesIO()
    empty.save(empty_buf)
    empty_model, _ = read_docx(empty_buf.getvalue())
    assert empty_model["blocks"] == [{"runs": []}]

    # Corrupt embedded image produces a warning instead of failing import.
    corrupt = BytesIO(example())
    out = BytesIO()
    with ZipFile(corrupt, "r") as zin, ZipFile(out, "w") as zout:
        for item in zin.infolist():
            raw = (
                b"\x89PNG\r\n\x1a\nbroken"
                if item.filename.startswith("word/media/")
                else zin.read(item)
            )
            zout.writestr(item, raw)
    corrupt_model, corrupt_warnings = read_docx(out.getvalue())
    assert any("省略" in w for w in corrupt_warnings)
    assert corrupt_model["blocks"]


def test_multilevel_undo_redo_and_collaboration(tmp_path):
    s, act, read = session(tmp_path / "undo.sqlite")
    m1 = word.plain("第一段")
    m2 = word.plain("第一段\n第二段")
    m3 = word.plain("第一段\n第二段\n第三段")
    assert act(m1, 0) == 1
    assert act(m2, 1) == 2
    assert act(m3, 2) == 3
    # Out-of-order undo of seq 1 while seq 2 and 3 are active must be rejected.
    with pytest.raises(Problem):
        act(kind="undo", ref=1)
    assert act(kind="undo", ref=3) == 4
    assert read()["values"]["body"] == "第一段\n第二段"
    assert act(kind="undo", ref=2) == 5
    assert read()["values"]["body"] == "第一段"
    assert act(kind="undo", ref=1) == 6
    assert read()["values"]["body"] == ""
    # Out-of-order redo of seq 4 before seq 6 must be rejected.
    with pytest.raises(Problem):
        act(kind="redo", ref=4)
    assert act(kind="redo", ref=6) == 7
    assert act(kind="redo", ref=5) == 8
    assert act(kind="redo", ref=4) == 9
    assert read()["values"]["body"] == "第一段\n第二段\n第三段"
    # Double undo of already-processed seq 3 must fail; undo of seq 9 succeeds.
    with pytest.raises(Problem):
        act(kind="undo", ref=3)
    assert act(kind="undo", ref=9) == 10
    assert read()["values"]["body"] == "第一段\n第二段"
    assert s.verify("docx") == 10

    # Multi-level undo and redo across teammate's non-overlapping edits
    # including paragraphs with shared prefixes ("第一段" / "第二段").
    s2, act2, read2 = session(tmp_path / "collab_undo.sqlite")
    act2(word.plain("基线"), 0, "owner")  # 1
    act2(word.plain("基线\n第一段"), 1, "owner")  # 2
    act2(word.plain("基线\n第一段\n第二段"), 2, "owner")  # 3
    act2(word.plain("基线\n第一段\n第二段\n队友段"), 3, "edit")  # 4
    act2(kind="undo", ref=3, role="owner")  # 5 -> 基线\n第一段\n队友段
    assert read2()["values"]["body"] == "基线\n第一段\n队友段"
    act2(kind="undo", ref=2, role="owner")  # 6 -> 基线\n队友段 (keeps edit's 队友段!)
    assert read2()["values"]["body"] == "基线\n队友段"
    act2(kind="redo", ref=6, role="owner")  # 7 -> 基线\n第一段\n队友段
    assert read2()["values"]["body"] == "基线\n第一段\n队友段"
    act2(word.plain("基线\n第一段\n队友段\n队友二"), 7, "edit")  # 8
    act2(kind="redo", ref=5, role="owner")  # 9 -> 基线\n第一段\n第二段\n队友段\n队友二
    assert read2()["values"]["body"] == "基线\n第一段\n第二段\n队友段\n队友二"
    assert s2.verify("docx") == 9

    # Concurrent edits in different table cells merge cleanly; page conflict raises Problem.
    s3, act3, read3 = session(tmp_path / "table_merge.sqlite")
    base_tbl = {
        "page": word.PAGE.copy(),
        "blocks": [
            {"cell": "1/2", "runs": [{"t": "左"}]},
            {"cell": "2/2", "runs": [{"t": "右"}]},
        ],
    }
    act3(base_tbl, 0, "owner")  # 1
    left_edit = deepcopy(base_tbl)
    left_edit["blocks"][0]["runs"][0]["t"] = "左改"
    right_edit = deepcopy(base_tbl)
    right_edit["blocks"][1]["runs"][0]["t"] = "右改"
    act3(left_edit, 1, "owner")  # 2
    act3(right_edit, 1, "edit")  # 3
    assert read3()["values"]["body"] == "左改\n右改"
    landscape = deepcopy(json.loads(read3()["values"]["_word"]))
    landscape["page"].update(w=1123, h=794)
    letter = deepcopy(json.loads(read3()["values"]["_word"]))
    letter["page"].update(w=816, h=1056)
    act3(landscape, 3, "owner")  # 4
    with pytest.raises(Problem):
        act3(letter, 3, "edit")
    assert s3.verify("docx") == 4


def test_revoked_user_file_action_closes_ws(tmp_path):
    store = Store(tmp_path / "revoke.sqlite")
    store.create("demo", "docx", actors["owner"], "docx")
    revoked = {"edit": False}

    def identity(ws):
        role = ws.query_params.get("as", "owner")

        def auth(db, team):
            check(not revoked.get(role, False), "无权限")
            return actors[role]

        return auth

    app = FastAPI()
    mount(app, store, identity, lambda ws: True)
    client = TestClient(app)
    with client.websocket_connect("/api/office/ws/docx?as=edit") as ws:
        assert ws.receive_json()["actor"]["role"] == "edit"
        revoked["edit"] = True
        ws.send_json({"file": "save"})
        with pytest.raises(WebSocketDisconnect) as exc:
            while True:
                ws.receive_json()
        assert exc.value.code == 4403


def test_reject_active_and_malformed():
    source = BytesIO(example())
    with ZipFile(source, "a") as z:
        z.writestr("word/vbaProject.bin", b"stub")
    with pytest.raises(ValueError):
        read_docx(source.getvalue())
    malformed = word.plain("文字")
    malformed["blocks"][0]["runs"][0]["font"] = "bad;display:none"
    with pytest.raises(ValueError):
        word.validate(malformed)


def session(path):
    store = Store(path)
    store.create("demo", "docx", actors["owner"], "docx")

    def perform(model=None, base=0, role="owner", kind="set", ref=0, epoch=1, **more):
        return store.apply(
            "docx",
            lambda *_: actors[role],
            Command(
                op=uuid.uuid4().hex,
                kind=kind,
                target="body",
                base=base,
                epoch=epoch,
                ref=ref,
                rich=word.encode(model) if model else "",
                value=word.text_of(model) if model else more.get("label", ""),
            ),
        )

    def current():
        return store.read("docx", lambda *_: actors["owner"])["state"]

    return store, perform, current


def test_merge_style_typing_undo_and_replay(tmp_path):
    s, act, read = session(tmp_path / "store.sqlite")
    model = word.plain("甲乙\n第二段")
    act(model)
    bold = deepcopy(model)
    bold["blocks"][0]["runs"][0]["bold"] = "1"
    act(bold, 1)
    act(word.plain("甲乙\n第二段末尾"), 1, "edit")
    merged = json.loads(read()["values"]["_word"])
    assert merged["blocks"][0]["runs"][0]["bold"] == "1"
    assert read()["values"]["body"] == "甲乙\n第二段末尾"
    act(kind="undo", ref=2)
    assert json.loads(read()["values"]["_word"]) == word.plain("甲乙\n第二段末尾")
    act(kind="redo", ref=4)
    assert json.loads(read()["values"]["_word"]) == merged
    assert s.verify("docx") == 5


def test_suggestion_layout_version_and_conflicts(tmp_path):
    s, act, read = session(tmp_path / "store.sqlite")
    model = word.plain("标题\n正文")
    act(model)
    model["page"].update(w=1123, h=794)
    model["blocks"][0]["style"] = "h1"
    act(model, 1, "edit", "suggest")
    assert read()["content"] == 1
    act(kind="accept", ref=2)
    assert read()["content"] == 3
    act(base=3, kind="version", label="定版")
    act(word.plain("替换内容"), 3)
    with pytest.raises(Problem):
        act(word.plain("另一版本"), 3, "edit")
    act(base=5, kind="restore", ref=4, label="回滚")
    assert json.loads(read()["values"]["_word"]) == model
    assert s.verify("docx") == 6
    with pytest.raises(Problem):
        act(model, 6, "view", epoch=2)


def test_pagination_flags(tmp_path):
    model = word.plain("小标题\n正文")
    model["blocks"][0].update(keepNext="1", keepLines="1", widow="0")
    model["blocks"][1].update(keepNext="0", keepLines="0", widow="1")
    raw = write_docx(model)
    native = Document(BytesIO(raw))
    assert native.paragraphs[0].paragraph_format.keep_with_next
    assert native.paragraphs[0].paragraph_format.keep_together
    assert native.paragraphs[0].paragraph_format.widow_control is False
    assert read_docx(raw)[0] == model
    store, act, read = session(tmp_path / "flow.db")
    act(model)
    act(kind="undo", ref=1)
    assert not read()["values"].get("_word")
    assert store.verify("docx") == 2


def test_page_field_word_resave_default_alignment():
    model = word.plain("测试")
    model["page"].update(
        header="页眉",
        pageNum="top-left",
        pageFormat="upperRoman",
        pageTotal="1",
        pageStart="7",
    )
    doc = Document(BytesIO(write_docx(model)))
    paragraph = doc.sections[0].header.paragraphs[-1]
    paragraph.alignment = None
    out = BytesIO()
    doc.save(out)
    assert read_docx(out.getvalue())[0] == model


def test_word_cached_page_number():
    doc = Document()
    p = doc.sections[0].footer.paragraphs[0]
    p.add_run("内部  ")
    for tag, value in (
        ("fldChar", "begin"),
        ("instrText", " PAGE "),
        ("fldChar", "separate"),
        ("t", "12"),
        ("fldChar", "end"),
    ):
        node = OxmlElement("w:" + tag)
        if tag == "fldChar":
            node.set(qn("w:fldCharType"), value)
        else:
            node.text = value
        p.add_run()._r.append(node)
    out = BytesIO()
    doc.save(out)
    model, _ = read_docx(out.getvalue())
    assert model["page"]["footer"] == "内部"
    assert model["page"]["pageNum"] == "bottom-center"


@pytest.mark.parametrize("edge", ["top", "bottom"])
@pytest.mark.parametrize("side", ["left", "center", "right"])
@pytest.mark.parametrize("fmt", sorted(word.PAGE_FORMATS))
def test_page_number_settings(edge, side, fmt):
    model = word.plain("一页正文")
    page = model["page"]
    page.update(
        header="页眉",
        footer="页脚",
        pageNum=edge + "-" + side,
        pageStart="7",
        pageTotal="1",
        pageFormat=fmt,
    )
    package = write_docx(model)
    doc = Document(BytesIO(package))
    section = doc.sections[0]
    target = section.header if edge == "top" else section.footer
    assert target._element.xpath(".//w:fldSimple/@w:instr") == ["PAGE", "NUMPAGES"]
    assert section._sectPr.xpath("./w:pgNumType/@w:start") == ["7"]
    restored, warnings = read_docx(package)
    assert not warnings
    assert restored == model
    page.pop("pageNum")
    page.pop("pageTotal")
    restored, _ = read_docx(write_docx(model))
    assert restored == model


@pytest.mark.parametrize(
    ("key", "value"),
    [
        ("pageNum", "center"),
        ("pageTotal", "yes"),
        ("pageStart", "0"),
        ("pageStart", "32768"),
        ("pageFormat", "unknown"),
    ],
)
def test_invalid_page_number_settings(key, value):
    model = word.plain("示例")
    model["page"][key] = value
    with pytest.raises(ValueError):
        word.validate(model)


def test_page_fields_and_number_styles():
    model = word.plain("甲\n乙\n丙\n丁")
    model["page"].update(footer="WEBPAGE", watermark="机密 & 草稿", bg="#FFF8EE")
    for block, style in zip(
        model["blocks"], ("roman", "alpha", "cjk", "square"), strict=True
    ):
        block.update(list="bullet" if style == "square" else "number", listStyle=style)
    package = write_docx(model)
    result, warnings = read_docx(package)
    assert not warnings
    assert result == model


def test_import_proof_and_private_original(tmp_path):
    import hashlib

    store, _, read = session(tmp_path / "proof.db")
    raw = example()
    model, _ = read_docx(raw)

    def owner(*_):
        return actors["owner"]

    cmd = Command(
        kind="set",
        target="body",
        op=uuid.uuid4().hex,
        source="A.docx · " + hashlib.sha256(raw).hexdigest(),
        value=word.text_of(model),
        rich=word.encode(model),
    )
    with pytest.raises(Problem):
        store.apply("docx", owner, cmd)
    with pytest.raises(Problem):
        store.apply("docx", owner, cmd, preview=(1, 0, "{}", raw))
    store.apply("docx", owner, cmd, preview=(1, 0, cmd.rich, raw))
    assert store.original("docx", owner, read()) == raw
    assert store.original("docx", lambda *_: actors["edit"], read()) is None
    assert store.verify("docx") == 1
    with store.db(True) as db:
        db.execute("UPDATE office_imports SET data=?", (b"bad",))
    with pytest.raises(Problem, match="原件校验失败"):
        store.verify("docx")


if __name__ == "__main__":
    path = Path("output/playwright")
    path.mkdir(parents=True, exist_ok=True)
    flow = word.plain("\n".join(["每行都是正文"] * 10 + ["随下段移动", "正文第二页"]))
    flow["page"]["h"] = 432
    flow["blocks"][-2]["keepNext"] = "1"
    (path / "flow.docx").write_bytes(write_docx(flow))
    (path / "fixture.docx").write_bytes(example())
    (path / "roundtrip.docx").write_bytes(write_docx(read_docx(example())[0]))
    tall = Document()
    tall.add_heading("跨页表格测试", 1)
    tbl = tall.add_table(rows=40, cols=3)
    tbl.style = "Table Grid"
    for r in range(40):
        tbl.cell(r, 0).text = f"条目 {r + 1}"
        tbl.cell(r, 1).text = f"规格说明第 {r + 1} 行"
        tbl.cell(r, 2).text = "正常"
    tall_buf = BytesIO()
    tall.save(tall_buf)
    (path / "tall-table.docx").write_bytes(tall_buf.getvalue())
    long_row = Document()
    grid = long_row.add_table(rows=2, cols=2)
    grid.cell(0, 0).text = "跨页单元格测试" * 400
    grid.cell(0, 1).text = "相邻列的内容" * 240
    grid.cell(1, 0).text = "最后一行"
    long_row.save(path / "long-row.docx")


def test_page_columns_roundtrip():
    model, _ = read_docx(example())
    model["page"] = {**model.get("page", {}), "cols": "2"}
    again, _ = read_docx(write_docx(model))
    assert again["page"]["cols"] == "2"
    model["page"]["cols"] = "5"
    with pytest.raises(ValueError):
        word.validate(model)


def test_native_math_image_layout_and_citation():
    model, _ = read_docx(example())
    picture = next(r for b in model["blocks"] for r in b["runs"] if "img" in r)
    picture.update(wrap="right", alt="条形图")
    tree = ["x=", ["f", [["rad", [], ["a"]]], [["sSup", ["b"], ["2"]]]]]
    tree.extend(
        [["sum", ["i=1"], ["n"], ["i"]], ["matrix2", ["a"], ["b"], ["c"], ["d"]]]
    )
    model["blocks"][1]["runs"].extend(
        [
            {"t": "\ufffc", "math": json.dumps(tree)},
            {"t": "\ufffc", "cite": json.dumps(["甲", "题名", "2026", "出版物"])},
        ]
    )
    data = write_docx(model)
    xml = ZipFile(BytesIO(data)).read("word/document.xml").decode()
    for tag in (
        "m:oMath",
        "m:f",
        "m:rad",
        "m:sSup",
        "m:m",
        "m:nary",
        "wp:anchor",
        "wp:wrapSquare",
    ):
        assert "<" + tag + ">" in xml or "<" + tag + " " in xml
    assert "（甲，2026）" in xml
    restored, _ = read_docx(data)
    runs = [r for b in restored["blocks"] for r in b["runs"]]
    assert json.loads(next(r["math"] for r in runs if "math" in r)) == tree
    assert any(r.get("wrap") == "right" and r.get("alt") == "条形图" for r in runs)
    for bad in ('[["f",[]]]', '[["unknown"]]', "null", '["\\u0000"]'):
        with pytest.raises(ValueError):
            word.validate(
                {**model, "blocks": [{"runs": [{"t": "\ufffc", "math": bad}]}]}
            )


def test_vertical_merge_validation_and_docx_roundtrip():
    # Vertical + horizontal combined merge roundtrips cleanly via native w:vMerge & w:gridSpan.
    model = {
        "page": word.PAGE.copy(),
        "blocks": [
            {"cell": "1/3", "runs": [{"t": "列一"}]},
            {"cell": "2/3", "runs": [{"t": "列二"}]},
            {"cell": "3/3", "runs": [{"t": "列三"}]},
            {"cell": "1/3", "vmerge": "restart", "runs": [{"t": "甲\n乙"}]},
            {"cell": "2/3", "runs": [{"t": "中一"}]},
            {"cell": "3/3", "runs": [{"t": "右一"}]},
            {"cell": "1/3", "vmerge": "continue", "runs": []},
            {"cell": "2/3", "runs": [{"t": "中二"}]},
            {"cell": "3/3", "runs": [{"t": "右二"}]},
            {
                "cell": "1/2",
                "span": "2",
                "vmerge": "restart",
                "runs": [{"t": "宽合并"}],
            },
            {"cell": "2/2", "runs": [{"t": "右三"}]},
            {"cell": "1/2", "span": "2", "vmerge": "continue", "runs": []},
            {"cell": "2/2", "runs": [{"t": "右四"}]},
        ],
    }
    word.validate(model)
    raw = write_docx(model)
    xml = ZipFile(BytesIO(raw)).read("word/document.xml").decode()
    assert 'w:vMerge w:val="restart"' in xml and "<w:vMerge/>" in xml
    assert 'w:gridSpan w:val="2"' in xml
    restored, warnings = read_docx(raw)
    assert not warnings
    assert restored == model

    # Invalid vertical merge structures must be rejected.
    orphan_continue = deepcopy(model)
    orphan_continue["blocks"][3].pop("vmerge")
    with pytest.raises(ValueError):
        word.validate(orphan_continue)

    non_empty_continue = deepcopy(model)
    non_empty_continue["blocks"][6]["runs"] = [{"t": "不应存在"}]
    with pytest.raises(ValueError):
        word.validate(non_empty_continue)

    mismatched_span = deepcopy(model)
    mismatched_span["blocks"][9]["span"] = "2"
    mismatched_span["blocks"][11].pop("span")
    with pytest.raises(ValueError):
        word.validate(mismatched_span)

    non_table_vmerge = {
        "page": word.PAGE.copy(),
        "blocks": [{"vmerge": "restart", "runs": [{"t": "x"}]}],
    }
    with pytest.raises(ValueError):
        word.validate(non_table_vmerge)

    # Probe file local-layout.docx (if present) imports, modifies, exports and re-imports cleanly.
    probe = Path("output/playwright/local-layout.docx")
    if probe.exists():
        m, _ = read_docx(probe.read_bytes())
        assert any(b.get("vmerge") == "restart" for b in m["blocks"])
        assert any(b.get("vmerge") == "continue" and not b["runs"] for b in m["blocks"])
        m["blocks"][0]["runs"] = [{"t": "已修改表头"}]
        re_data = write_docx(m)
        re_m, _ = read_docx(re_data)
        assert re_m == m


def test_picture_five_wrap_modes_and_transforms_roundtrip():
    base_model, _ = read_docx(example())
    pic_run = next(r for b in base_model["blocks"] for r in b["runs"] if "img" in r)
    for wrap_mode in ("", "left", "right", "behind", "front", "block"):
        m = {
            "page": word.PAGE.copy(),
            "blocks": [
                {
                    "runs": [
                        {"t": "环绕测试正文"},
                        {
                            "t": "\ufffc",
                            "img": pic_run["img"],
                            "width": "240",
                            **({"wrap": wrap_mode} if wrap_mode else {}),
                            **(
                                {"px": "42", "py": "18"}
                                if wrap_mode in ("behind", "front")
                                else {}
                            ),
                            "rot": "90",
                            "crop": "10,5,10,5",
                            "transp": "25",
                            "imgBorder": "#185ABD:2",
                            "alt": "图表样本",
                        },
                    ]
                }
            ],
        }
        data = write_docx(m)
        xml = ZipFile(BytesIO(data)).read("word/document.xml").decode()
        if wrap_mode == "behind":
            assert 'behindDoc="1"' in xml and "wp:wrapNone" in xml
        elif wrap_mode == "front":
            assert 'behindDoc="0"' in xml and "wp:wrapNone" in xml
        elif wrap_mode in ("left", "right"):
            assert "wp:wrapSquare" in xml
        elif wrap_mode == "block":
            assert "wp:wrapTopAndBottom" in xml
        else:
            assert "wp:inline" in xml
        restored, _ = read_docx(data)
        r_pic = next(r for r in restored["blocks"][0]["runs"] if "img" in r)
        assert r_pic.get("wrap", "") == wrap_mode
        assert r_pic.get("rot") == "90"
        assert r_pic.get("crop") == "10,5,10,5"
        assert r_pic.get("transp") == "25"
        assert r_pic.get("imgBorder") == "#185ABD:2"
        if wrap_mode in ("behind", "front"):
            assert r_pic.get("px") == "42" and r_pic.get("py") == "18"

    # Invalid crop sum >= 90 must fail validation.
    bad_crop = deepcopy(base_model)
    next(r for b in bad_crop["blocks"] for r in b["runs"] if "img" in r)["crop"] = (
        "50,0,45,0"
    )
    with pytest.raises(ValueError):
        word.validate(bad_crop)


def test_docx_native_revisions_and_external_isolation(tmp_path):
    from office.docx_io import read_docx_with_revisions

    # Build a DOCX with native w:del and w:ins.
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("项目")
    d = OxmlElement("w:del")
    d.set(qn("w:id"), "1")
    d.set(qn("w:author"), "External Reviewer")
    d.set(qn("w:date"), "2026-01-01T10:00:00Z")
    dr = OxmlElement("w:r")
    dt = OxmlElement("w:delText")
    dt.text = "旧版"
    dr.append(dt)
    d.append(dr)
    p._p.append(d)
    ins = OxmlElement("w:ins")
    ins.set(qn("w:id"), "2")
    ins.set(qn("w:author"), "External Reviewer")
    ins.set(qn("w:date"), "2026-01-01T10:00:00Z")
    ir = OxmlElement("w:r")
    it = OxmlElement("w:t")
    it.text = "新版"
    ir.append(it)
    ins.append(ir)
    p._p.append(ins)
    p.add_run("方案")
    buf = BytesIO()
    doc.save(buf)
    raw = buf.getvalue()

    base_m, warnings, rev_m, revs = read_docx_with_revisions(raw)
    assert word.text_of(base_m) == "项目旧版方案"
    assert word.text_of(rev_m) == "项目新版方案"
    assert len(revs) == 2 and any("外部修订" in w for w in warnings)

    # Import into Store with preview: commits base + external suggestion in same transaction.
    import hashlib

    store, _, read = session(tmp_path / "ext_rev.db")
    cmd = Command(
        kind="set",
        target="body",
        op=uuid.uuid4().hex,
        source="Probe.docx · " + hashlib.sha256(raw).hexdigest(),
        value=word.text_of(base_m),
        rich=word.encode(base_m),
    )
    store.apply(
        "docx",
        lambda *_: actors["owner"],
        cmd,
        preview=(1, 0, cmd.rich, raw, (word.encode(rev_m), revs)),
    )
    st = read()
    assert st["values"]["body"] == "项目旧版方案"
    suggs = list(st["suggestions"].values())
    assert len(suggs) == 1
    assert suggs[0]["actor"] == "__external__"
    assert "External Reviewer" in suggs[0]["name"]
    assert suggs[0]["change"] == {"start": 2, "removed": "旧", "inserted": "新"}
    assert store.verify("docx") == 2

    # Export with pending revisions preserves native w:del and w:ins.
    exported = write_docx(base_m, revisions=suggs)
    xml = ZipFile(BytesIO(exported)).read("word/document.xml").decode()
    assert "<w:del " in xml and "<w:ins " in xml
    re_base, _, re_rev, re_list = read_docx_with_revisions(exported)
    assert word.text_of(re_base) == "项目旧版方案"
    assert word.text_of(re_rev) == "项目新版方案"
    assert len(re_list) == 2

    # Unsupported moveFrom / rPrChange must still be rejected explicitly.
    bad_doc = Document()
    bp = bad_doc.add_paragraph("移动测试")
    mf = OxmlElement("w:moveFrom")
    mf.set(qn("w:id"), "1")
    bp._p.append(mf)
    bbuf = BytesIO()
    bad_doc.save(bbuf)
    with pytest.raises(ValueError, match="暂不支持的修订类型"):
        read_docx(bbuf.getvalue())

    # Probe file Core-Layout-Probe.docx (if present) imports without silent revision loss.
    probe = Path("output/playwright/Core-Layout-Probe.docx")
    if probe.exists():
        pb, pw, pr, pl = read_docx_with_revisions(probe.read_bytes())
        assert pr is not None and len(pl) >= 2 and any("外部修订" in w for w in pw)
        assert "旧版" in word.text_of(pb) and "新版" in word.text_of(pr)


def test_ten_equation_categories_omml_roundtrip():
    trees = [
        # 1. Scripts (incl. prescript)
        [["sPre", ["a"], ["b"], ["X"]], "+", ["sSubSup", ["x"], ["i"], ["2"]]],
        # 2. Fractions (stacked, skewed, linear)
        [["f", ["a"], ["b"]], "+", ["fSkw", ["1"], ["2"]], "+", ["fLin", ["c"], ["d"]]],
        # 3. Brackets / Delimiters
        [
            ["dParen", ["x"]],
            ["dBrack", ["y"]],
            ["dBrace", ["z"]],
            ["dAngle", ["u"]],
            ["dAbs", ["v"]],
            ["dNorm", ["w"]],
        ],
        # 4. Radicals
        [["rad", [], ["x"]], "+", ["rad", ["3"], ["y"]]],
        # 5. Accents & Bars
        [
            ["accDot", ["x"]],
            ["accDdot", ["x"]],
            ["accHat", ["x"]],
            ["accVec", ["a"]],
            ["accTilde", ["x"]],
            ["barTop", ["AB"]],
            ["barBot", ["x"]],
        ],
        # 6. Large operators
        [
            ["sum", ["i=1"], ["n"], ["x"]],
            ["prod", ["k=1"], ["m"], ["a"]],
            ["union", ["i"], ["n"], ["A"]],
            ["inter", ["i"], ["n"], ["B"]],
        ],
        # 7. Functions
        [["func", ["sin"], ["x"]], "+", ["func", ["cos"], ["y"]]],
        # 8. Integrals (single, double, triple, contour)
        [
            ["integral", ["0"], ["1"], ["x"]],
            ["iint", ["D"], [], ["f"]],
            ["iiint", ["V"], [], ["g"]],
            ["oint", ["C"], [], ["F"]],
        ],
        # 9. Limits & Logs
        [
            ["limLow", ["lim"], ["x→∞"]],
            ["func", [["sSub", ["log"], ["2"]]], ["x"]],
            ["func", ["ln"], ["x"]],
        ],
        # 10. Operators & Matrices
        [
            ["limUpp", ["→"], ["f"]],
            ["matrix2", ["1"], ["0"], ["0"], ["1"]],
            ["matrix3", ["1"], ["0"], ["0"], ["0"], ["1"], ["0"], ["0"], ["0"], ["1"]],
        ],
    ]
    model = {
        "page": word.PAGE.copy(),
        "blocks": [{"runs": [{"t": "\ufffc", "math": json.dumps(t)}]} for t in trees],
    }
    data = write_docx(model)
    restored, warnings = read_docx(data)
    assert not warnings
    for i, expected in enumerate(trees):
        got = json.loads(restored["blocks"][i]["runs"][0]["math"])
        assert got == expected

    probe = Path("output/playwright/native-equations.docx")
    if probe.exists():
        pm, _ = read_docx(probe.read_bytes())
        re_pm, _ = read_docx(write_docx(pm))
        assert re_pm == pm


def test_table_row_height_and_column_width_roundtrip():
    model = {
        "page": word.PAGE.copy(),
        "blocks": [
            {"cell": "1/3", "rowH": "68", "colW": "300", "runs": [{"t": "宽列"}]},
            {"cell": "2/3", "colW": "140", "runs": [{"t": "中列"}]},
            {"cell": "3/3", "colW": "120", "runs": [{"t": "窄列"}]},
            {"cell": "1/3", "rowH": "44", "colW": "300", "runs": [{"t": "甲"}]},
            {"cell": "2/3", "colW": "140", "runs": [{"t": "乙"}]},
            {"cell": "3/3", "colW": "120", "runs": [{"t": "丙"}]},
        ],
    }
    word.validate(model)
    raw = write_docx(model)
    xml = ZipFile(BytesIO(raw)).read("word/document.xml").decode()
    assert 'w:trHeight w:val="1020"' in xml
    assert 'w:tcW w:w="4500"' in xml
    restored, warnings = read_docx(raw)
    assert not warnings
    assert restored == model

    # Out-of-range and non-table rowH/colW must fail validation.
    for bad in (
        {"page": word.PAGE.copy(), "blocks": [{"rowH": "50", "runs": [{"t": "正文"}]}]},
        {"page": word.PAGE.copy(), "blocks": [{"colW": "120", "runs": [{"t": "正文"}]}]},
        {"page": word.PAGE.copy(), "blocks": [{"cell": "1/1", "rowH": "10", "runs": []}]},
        {"page": word.PAGE.copy(), "blocks": [{"cell": "1/1", "colW": "15", "runs": []}]},
    ):
        with pytest.raises(ValueError):
            word.validate(bad)


def test_layout_columns_breaks_spacing_and_tabs_roundtrip():
    model = {
        "page": {
            **word.PAGE,
            "w": 816,
            "h": 1344,
            "top": 76,
            "bottom": 76,
            "left": 83,
            "right": 83,
            "cols": "left",
            "colGap": "42",
            "colRule": "1",
            "tabStop": "64",
        },
        "blocks": [
            {
                "indent": "32",
                "rightIndent": "28",
                "first": "-24",
                "lineRule": "exact",
                "line": "24",
                "before": "12",
                "after": "8",
                "contextual": "1",
                "tabs": "113:right:dot;246:center:none",
                "runs": [{"t": "高级段落样式与制表位测试"}],
            },
            {
                "colBreak": "1",
                "lineRule": "atLeast",
                "line": "18",
                "contextual": "1",
                "runs": [{"t": "分栏符后的第二栏段落"}],
            },
        ],
    }
    word.validate(model)
    raw = write_docx(model)
    with ZipFile(BytesIO(raw)) as zf:
        doc_xml = zf.read("word/document.xml").decode()
        settings_xml = zf.read("word/settings.xml").decode()
    assert 'w:sep="1"' in doc_xml
    assert 'w:equalWidth="0"' in doc_xml
    assert 'w:type="column"' in doc_xml
    assert 'w:lineRule="exact"' in doc_xml
    assert 'w:lineRule="atLeast"' in doc_xml
    assert "w:contextualSpacing" in doc_xml
    assert 'w:leader="dot"' in doc_xml
    assert "w:defaultTabStop" in settings_xml

    restored, warnings = read_docx(raw)
    assert not warnings
    assert restored["page"]["cols"] == "left"
    assert restored["page"]["colGap"] == "42"
    assert restored["page"]["colRule"] == "1"
    assert restored["page"]["tabStop"] == "64"
    assert restored["blocks"][0]["rightIndent"] == "28"
    assert restored["blocks"][0]["first"] == "-24"
    assert restored["blocks"][0]["lineRule"] == "exact"
    assert restored["blocks"][0]["line"] == "24"
    assert restored["blocks"][0]["contextual"] == "1"
    assert restored["blocks"][0]["tabs"] == "113:right:dot;246:center:none"
    assert restored["blocks"][1]["colBreak"] == "1"
    assert restored["blocks"][1]["lineRule"] == "atLeast"
    assert restored["blocks"][1]["line"] == "18"

    # Right-biased unequal columns roundtrip too.
    m_right = deepcopy(model)
    m_right["page"]["cols"] = "right"
    r_right, _ = read_docx(write_docx(m_right))
    assert r_right["page"]["cols"] == "right"

    # Validation rejects invalid lineRule/line, invalid tabs, and colBreak inside table cell.
    for bad in (
        {
            "page": {**word.PAGE, "cols": "4"},
            "blocks": [{"runs": [{"t": "x"}]}],
        },
        {
            "page": word.PAGE.copy(),
            "blocks": [{"lineRule": "exact", "line": "2", "runs": [{"t": "x"}]}],
        },
        {
            "page": word.PAGE.copy(),
            "blocks": [{"tabs": "5:left:none", "runs": [{"t": "x"}]}],
        },
        {
            "page": word.PAGE.copy(),
            "blocks": [{"cell": "1/1", "colBreak": "1", "runs": [{"t": "x"}]}],
        },
    ):
        with pytest.raises(ValueError):
            word.validate(bad)


def test_endnotes_diff_headers_and_list_start_roundtrip():
    fn = json.dumps(["note", "Pfn1", "第一条脚注说明"], ensure_ascii=False)
    en1 = json.dumps(["endnote", "Pen1", "第一条尾注说明"], ensure_ascii=False)
    en2 = json.dumps(["endnote", "Pen2", "第二条尾注说明"], ensure_ascii=False)
    ref_en = json.dumps(["ref", "Pen1", "number", "1"], ensure_ascii=False)
    model = {
        "page": {
            **word.PAGE,
            "header": "奇数页页眉",
            "footer": "奇数页页脚",
            "diffFirst": "1",
            "headerFirst": "首页专属页眉",
            "footerFirst": "首页专属页脚",
            "diffOddEven": "1",
            "headerEven": "偶数页页眉",
            "footerEven": "偶数页页脚",
            "pageNum": "bottom-center",
        },
        "blocks": [
            {
                "runs": [
                    {"t": "正文含脚注"},
                    {"t": "\ufffc", "paper": fn},
                    {"t": "与尾注"},
                    {"t": "\ufffc", "paper": en1},
                ]
            },
            {
                "list": "number",
                "listStyle": "decimal",
                "listStart": "5",
                "runs": [{"t": "从 5 开始的列表项"}],
            },
            {
                "list": "number",
                "listStyle": "decimal",
                "runs": [{"t": "顺延为 6 的列表项"}],
            },
            {
                "list": "number",
                "listStyle": "decimal",
                "listStart": "1",
                "runs": [{"t": "重启于 1 的列表项"}],
            },
            {
                "runs": [
                    {"t": "第二条尾注"},
                    {"t": "\ufffc", "paper": en2},
                    {"t": "及引用"},
                    {"t": "\ufffc", "paper": ref_en},
                ]
            },
        ],
    }
    word.validate(model)
    raw = write_docx(model)
    with ZipFile(BytesIO(raw)) as zf:
        names = set(zf.namelist())
        assert "word/footnotes.xml" in names
        assert "word/endnotes.xml" in names
        doc_xml = zf.read("word/document.xml").decode()
        end_xml = zf.read("word/endnotes.xml").decode()
        num_xml = zf.read("word/numbering.xml").decode()
        set_xml = zf.read("word/settings.xml").decode()
    assert "w:endnoteReference" in doc_xml
    assert "第一条尾注说明" in end_xml and "第二条尾注说明" in end_xml
    assert "w:titlePg" in doc_xml
    assert "w:evenAndOddHeaders" in set_xml
    assert 'w:startOverride w:val="5"' in num_xml

    restored, warnings = read_docx(raw)
    assert all("尾注" not in w and "缺失" not in w for w in warnings)
    assert restored["page"]["diffFirst"] == "1"
    assert restored["page"]["headerFirst"] == "首页专属页眉"
    assert restored["page"]["footerFirst"] == "首页专属页脚"
    assert restored["page"]["diffOddEven"] == "1"
    assert restored["page"]["headerEven"] == "偶数页页眉"
    assert restored["page"]["footerEven"] == "偶数页页脚"
    assert restored["blocks"][1]["listStart"] == "5"
    assert "listStart" not in restored["blocks"][2]
    assert restored["blocks"][3]["listStart"] == "1"
    papers = [
        json.loads(r["paper"])
        for b in restored["blocks"]
        for r in b["runs"]
        if "paper" in r
    ]
    assert ["note", "Pfn1", "第一条脚注说明"] in papers
    assert ["endnote", "Pen1", "第一条尾注说明"] in papers
    assert ["endnote", "Pen2", "第二条尾注说明"] in papers
    assert ["ref", "Pen1", "number", "1"] in papers

    # Validation rejects listStart without numbered list, and duplicate endnote keys.
    with pytest.raises(ValueError):
        word.validate(
            {
                "page": word.PAGE.copy(),
                "blocks": [{"list": "bullet", "listStart": "3", "runs": [{"t": "x"}]}],
            }
        )
    with pytest.raises(ValueError):
        word.validate(
            {
                "page": word.PAGE.copy(),
                "blocks": [
                    {
                        "runs": [
                            {"t": "\ufffc", "paper": en1},
                            {"t": "\ufffc", "paper": en1},
                        ]
                    }
                ],
            }
        )


def test_tof_bookmarks_and_native_comments_roundtrip():
    tof_fig = json.dumps(["tof", "图", "dots", "1", "1"], ensure_ascii=False)
    tof_tbl = json.dumps(["tof", "表", "line", "0", "1"], ensure_ascii=False)
    cap_fig = json.dumps(["caption", "Pcap1", "图"], ensure_ascii=False)
    cap_tbl = json.dumps(["caption", "Pcap2", "表"], ensure_ascii=False)
    bm1 = json.dumps(["bookmark", "Pbm1", "研究方法"], ensure_ascii=False)
    bm2 = json.dumps(["bookmark", "Pbm2", "sec_results"], ensure_ascii=False)
    ref_bm = json.dumps(["ref", "Pbm1", "text", "1"], ensure_ascii=False)
    ref_bm_page = json.dumps(["ref", "Pbm2", "page", "1"], ensure_ascii=False)

    model = {
        "page": word.PAGE.copy(),
        "blocks": [
            {"runs": [{"t": "\ufffc", "paper": tof_fig}]},
            {"runs": [{"t": "\ufffc", "paper": tof_tbl}]},
            {
                "runs": [
                    {"t": "引言正文：这里有"},
                    {"t": "加粗关键句", "bold": "1"},
                    {"t": "与"},
                    {"t": "\ufffc", "paper": bm1},
                    {"t": "书签锚点。"},
                ]
            },
            {
                "align": "center",
                "runs": [{"t": "\ufffc", "paper": cap_fig}, {"t": " 校园网络拓扑"}],
            },
            {
                "align": "center",
                "runs": [{"t": "\ufffc", "paper": cap_tbl}, {"t": " 指标汇总"}],
            },
            {
                "runs": [
                    {"t": "结论见"},
                    {"t": "\ufffc", "paper": bm2},
                    {"t": "以及交叉引用"},
                    {"t": "\ufffc", "paper": ref_bm},
                    {"t": "第"},
                    {"t": "\ufffc", "paper": ref_bm_page},
                    {"t": "页。"},
                ]
            },
        ],
    }
    word.validate(model)
    body_text = word.text_of(model)
    target_quote = "加粗关键句"
    q_start = body_text.index(target_quote)
    q_end = q_start + len(target_quote)
    comments = [
        {
            "seq": 10,
            "actor": "owner",
            "name": "张三",
            "stamp": 1735600000.0,
            "target": "body",
            "text": "请补充关键句的数据来源",
            "anchor": {"start": q_start, "end": q_end, "quote": target_quote},
            "resolved": False,
            "replies": [{"name": "李四", "text": "已在附录补充"}],
        },
        {
            "seq": 11,
            "actor": "edit",
            "name": "李四",
            "stamp": 1735600100.0,
            "target": "body",
            "text": "已完成格式核对",
            "anchor": {"start": body_text.index("结论见"), "end": body_text.index("结论见") + 3, "quote": "结论见"},
            "resolved": True,
            "replies": [],
        },
        {
            "seq": 12,
            "actor": "owner",
            "name": "张三",
            "stamp": 1735600200.0,
            "target": "body",
            "text": "全局审阅意见（无锚点）",
            "resolved": False,
            "replies": [],
        },
    ]

    raw = write_docx(model, comments=comments)
    with ZipFile(BytesIO(raw)) as zf:
        names = set(zf.namelist())
        assert "word/comments.xml" in names
        assert "word/commentsExtended.xml" in names
        doc_xml = zf.read("word/document.xml").decode()
        cmt_xml = zf.read("word/comments.xml").decode()
        ext_xml = zf.read("word/commentsExtended.xml").decode()
    assert r'TOC \c "图"' in doc_xml
    assert r'TOC \c "表"' in doc_xml
    assert 'w:name="研究方法"' in doc_xml
    assert 'w:name="sec_results"' in doc_xml
    assert "w:commentRangeStart" in doc_xml and "w:commentRangeEnd" in doc_xml
    assert "请补充关键句的数据来源" in cmt_xml
    assert "[回复 · 李四] 已在附录补充" in cmt_xml
    assert 'done="1"' in ext_xml

    imported_comments = []
    restored, warnings = read_docx(raw, comments_out=imported_comments)
    assert any("外部批注" in w for w in warnings)
    assert all("不会导入" not in w for w in warnings)
    papers = [
        json.loads(r["paper"])
        for b in restored["blocks"]
        for r in b["runs"]
        if "paper" in r
    ]
    assert ["tof", "图", "dots", "1", "1"] in papers
    assert ["tof", "表", "line", "0", "1"] in papers
    bm_entries = {p[2]: p[1] for p in papers if p[0] == "bookmark"}
    assert set(bm_entries) == {"研究方法", "sec_results"}
    assert ["ref", bm_entries["研究方法"], "text", "1"] in papers
    assert ["ref", bm_entries["sec_results"], "page", "1"] in papers
    # Bold run formatting preserved even with commentRangeStart/End injected around it.
    assert any(r.get("t") == "加粗关键句" and r.get("bold") == "1" for r in restored["blocks"][2]["runs"])

    assert len(imported_comments) == 3
    by_text = {c["text"]: c for c in imported_comments}
    c0 = by_text["请补充关键句的数据来源"]
    assert c0["author"] == "张三"
    assert c0["resolved"] is False
    assert c0["replies"] == [{"name": "李四", "text": "已在附录补充"}]
    assert c0["anchor"]["quote"] == "加粗关键句"
    restored_text = word.text_of(restored)
    assert restored_text[c0["anchor"]["start"] : c0["anchor"]["end"]] == "加粗关键句"
    c1 = by_text["已完成格式核对"]
    assert c1["resolved"] is True
    assert c1["anchor"]["quote"] == "结论见"
    c2 = by_text["全局审阅意见（无锚点）"]
    assert "anchor" not in c2

    # Validation rejects duplicate bookmark names (case-insensitive), bad prefix, bad tof label.
    for bad_paper in (
        json.dumps(["tof", "章节", "dots", "1", "1"], ensure_ascii=False),
        json.dumps(["bookmark", "PbmX", "ChReserved"], ensure_ascii=False),
        json.dumps(["bookmark", "PbmX", "123invalid"], ensure_ascii=False),
    ):
        with pytest.raises(ValueError):
            word.validate(
                {"page": word.PAGE.copy(), "blocks": [{"runs": [{"t": "\ufffc", "paper": bad_paper}]}]}
            )
    with pytest.raises(ValueError):
        word.validate(
            {
                "page": word.PAGE.copy(),
                "blocks": [
                    {
                        "runs": [
                            {"t": "\ufffc", "paper": json.dumps(["bookmark", "PbmA", "Alpha"])},
                            {"t": "\ufffc", "paper": json.dumps(["bookmark", "PbmB", "alpha"])},
                        ]
                    }
                ],
            }
        )


def test_multi_section_breaks_headers_and_page_numbers_roundtrip():
    sec_list = [
        {
            "w": 1123,
            "h": 794,
            "cols": "2",
            "colRule": "1",
            "linkHeader": "0",
            "header": "第二节独立横向页眉",
            "footer": "第二节独立页脚",
            "pageFormat": "decimal",
            "pageStart": "1",
        },
        {
            "cols": "1",
            "linkHeader": "1",
        },
    ]
    model = {
        "page": {
            **word.PAGE,
            "header": "第一节罗马页眉",
            "footer": "第一节页脚",
            "pageNum": "bottom-center",
            "pageFormat": "lowerRoman",
            "pageStart": "1",
            "sections": json.dumps(sec_list, ensure_ascii=False),
        },
        "blocks": [
            {"runs": [{"t": "第一节目录前导内容"}]},
            {"secBreak": "nextPage", "runs": [{"t": "第二节正文（下一页分节、横向两栏、独立页眉、页码重置为1）"}]},
            {"secBreak": "continuous", "runs": [{"t": "第三节连续分节（链接上一节页眉、续前节页码）"}]},
        ],
    }
    word.validate(model)
    raw = write_docx(model)
    with ZipFile(BytesIO(raw)) as zf:
        dxml = zf.read("word/document.xml").decode()
    assert 'w:val="continuous"' in dxml
    assert 'w:orient="landscape"' in dxml
    assert 'w:fmt="lowerRoman"' in dxml
    assert 'w:fmt="decimal"' in dxml

    restored, warnings = read_docx(raw)
    assert all("单节" not in w and "统一使用第一节" not in w for w in warnings)
    assert restored["blocks"][1]["secBreak"] == "nextPage"
    assert restored["blocks"][2]["secBreak"] == "continuous"
    parsed_secs = json.loads(restored["page"]["sections"])
    assert len(parsed_secs) == 2
    assert parsed_secs[0]["w"] == 1123 and parsed_secs[0]["h"] == 794
    assert parsed_secs[0]["cols"] == "2" and parsed_secs[0]["colRule"] == "1"
    assert parsed_secs[0]["linkHeader"] == "0"
    assert parsed_secs[0]["header"] == "第二节独立横向页眉"
    assert parsed_secs[0]["footer"] == "第二节独立页脚"
    assert parsed_secs[0]["pageFormat"] == "decimal" and parsed_secs[0]["pageStart"] == "1"
    assert parsed_secs[1]["linkHeader"] == "1"

    # Validation rejects secBreak inside table cell and invalid section config.
    with pytest.raises(ValueError):
        word.validate(
            {
                "page": word.PAGE.copy(),
                "blocks": [{"cell": "1/1", "secBreak": "nextPage", "runs": [{"t": "x"}]}],
            }
        )
    with pytest.raises(ValueError):
        word.validate(
            {
                "page": {**word.PAGE, "sections": json.dumps([{"badKey": "1"}])},
                "blocks": [{"runs": [{"t": "x"}]}],
            }
        )


def test_table_fit_repeat_header_and_image_page_anchor_roundtrip():
    import base64

    buf = BytesIO()
    Image.new("RGB", (40, 30), "#446995").save(buf, format="PNG")
    img = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
    model = {
        "page": word.PAGE.copy(),
        "blocks": [
            {
                "cell": "1/2",
                "tblFit": "fixed",
                "tblHeader": "1",
                "colW": "180",
                "runs": [{"t": "编号"}],
            },
            {
                "cell": "2/2",
                "colW": "360",
                "runs": [{"t": "说明"}],
            },
            {
                "cell": "1/2",
                "colW": "180",
                "runs": [{"t": "1"}],
            },
            {
                "cell": "2/2",
                "colW": "360",
                "runs": [{"t": "正文行"}],
            },
            {
                "runs": [
                    {
                        "t": "\ufffc",
                        "img": img,
                        "width": "120",
                        "wrap": "front",
                        "px": "60",
                        "py": "80",
                        "imgAnchor": "page",
                    }
                ]
            },
        ],
    }
    word.validate(model)
    raw = write_docx(model)
    with ZipFile(BytesIO(raw)) as zf:
        dxml = zf.read("word/document.xml").decode()
    assert 'w:tblLayout w:type="fixed"' in dxml
    assert "<w:tblHeader" in dxml
    assert 'relativeFrom="page"' in dxml

    restored, warnings = read_docx(raw)
    assert not warnings
    assert restored["blocks"][0]["tblFit"] == "fixed"
    assert restored["blocks"][0]["tblHeader"] == "1"
    assert "tblHeader" not in restored["blocks"][2]
    pic_run = restored["blocks"][4]["runs"][0]
    assert pic_run["imgAnchor"] == "page"
    assert pic_run["wrap"] == "front"

    # Content autofit roundtrip
    m_content = deepcopy(model)
    m_content["blocks"][0]["tblFit"] = "content"
    r_content, _ = read_docx(write_docx(m_content))
    assert r_content["blocks"][0]["tblFit"] == "content"

    # Validation rejects tblHeader/tblFit outside table cell and imgAnchor without img.
    for bad in (
        {"page": word.PAGE.copy(), "blocks": [{"tblHeader": "1", "runs": [{"t": "x"}]}]},
        {"page": word.PAGE.copy(), "blocks": [{"tblFit": "fixed", "runs": [{"t": "x"}]}]},
        {"page": word.PAGE.copy(), "blocks": [{"runs": [{"t": "x", "imgAnchor": "page"}]}]},
    ):
        with pytest.raises(ValueError):
            word.validate(bad)


def test_multilevel_custom_styles_fields_notes_and_cite_style_roundtrip():
    cs = [
        {
            "id": "cs_abs1",
            "name": "摘要样式",
            "font": "楷体",
            "size": "12",
            "color": "#185abd",
            "bold": "1",
            "italic": "0",
            "align": "justify",
            "before": "6",
            "after": "6",
            "indent": "12",
            "line": "1.5",
        }
    ]
    fld_open = json.dumps(["field", "Pfld1", "NUMWORDS", "128", "0"], ensure_ascii=False)
    fld_locked = json.dumps(["field", "Pfld2", "DATE", "2026年12月31日", "1"], ensure_ascii=False)
    cite1 = json.dumps(["张三", "城市交通网络", "2026", "测绘学报"], ensure_ascii=False)
    model = {
        "page": {
            **word.PAGE,
            "headingNum": "chapter",
            "customStyles": json.dumps(cs, ensure_ascii=False),
            "fnFmt": "upperRoman",
            "fnStart": "3",
            "enFmt": "decimal",
            "enStart": "10",
            "citeStyle": "numeric",
        },
        "blocks": [
            {"style": "h1", "runs": [{"t": "绪论"}]},
            {"style": "cs_abs1", "runs": [{"t": "这是使用自定义样式的摘要段落。"}]},
            {
                "runs": [
                    {"t": "字数："},
                    {"t": "\ufffc", "paper": fld_open},
                    {"t": "；锁定日期："},
                    {"t": "\ufffc", "paper": fld_locked},
                    {"t": "；文献"},
                    {"t": "\ufffc", "cite": cite1},
                ]
            },
        ],
    }
    word.validate(model)
    raw = write_docx(model)
    with ZipFile(BytesIO(raw)) as zf:
        dxml = zf.read("word/document.xml").decode()
        sxml = zf.read("word/settings.xml").decode()
        stxml = zf.read("word/styles.xml").decode()
    assert 'w:styleId="cs_abs1"' in stxml and 'w:val="摘要样式"' in stxml
    assert 'w:fldLock="true"' in dxml
    assert "[1]" in dxml
    assert "w:footnotePr" in sxml and "w:endnotePr" in sxml
    assert 'w:name="coHeadingNum"' in sxml and 'w:name="coCiteStyle"' in sxml

    restored, _ = read_docx(raw)
    assert restored["page"]["headingNum"] == "chapter"
    assert restored["page"]["citeStyle"] == "numeric"
    assert restored["page"]["fnFmt"] == "upperRoman" and restored["page"]["fnStart"] == "3"
    assert restored["page"]["enFmt"] == "decimal" and restored["page"]["enStart"] == "10"
    restored_cs = json.loads(restored["page"]["customStyles"])
    assert len(restored_cs) == 1 and restored_cs[0]["id"] == "cs_abs1" and restored_cs[0]["name"] == "摘要样式"
    assert restored["blocks"][1]["style"] == "cs_abs1"
    flds = [
        json.loads(r["paper"])
        for r in restored["blocks"][2]["runs"]
        if "paper" in r and json.loads(r["paper"])[0] == "field"
    ]
    assert any(f[2] == "NUMWORDS" and f[3] == "128" and f[4] == "0" for f in flds)
    assert any(f[2] == "DATE" and f[3] == "2026年12月31日" and f[4] == "1" for f in flds)

    # Reject invalid field code or bad custom style ID.
    for bad in (
        {"page": {**word.PAGE, "headingNum": "bad"}, "blocks": [{"runs": [{"t": "x"}]}]},
        {"page": word.PAGE.copy(), "blocks": [{"runs": [{"t": "\ufffc", "paper": json.dumps(["field", "Pf1", "EVAL", "1", "0"])}]}]},
        {"page": {**word.PAGE, "customStyles": json.dumps([{"id": "bad_id", "name": "x"}])}, "blocks": [{"runs": [{"t": "x"}]}]},
    ):
        with pytest.raises(ValueError):
            word.validate(bad)
