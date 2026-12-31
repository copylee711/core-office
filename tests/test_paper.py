"""Synthetic thesis. All documents are generated in memory."""

import json
from copy import deepcopy
from io import BytesIO
from zipfile import ZipFile

import pytest

from office import word
from office.docx_io import read_docx, write_docx
from office.paper_io import pack


def atom(*data):
    return {"t": "\ufffc", "paper": pack(data)}


def thesis():
    m = word.plain("\n1 引言\n测量结果\n 示例\n[1] 示例文献\n")
    m["page"]["h1"] = pack(
        ["宋体", "20", "#892212", "1", "center", "6", "4", "1", "0", "1", "1.5"]
    )
    toc, h, b, c, bib, refs = m["blocks"]
    toc["runs"] = [atom("toc", "2", "line", "1", "1")]
    h.update(style="h1", anchor="Intro")
    b["runs"].append(atom("note", "Note", "普通 [1]  与脚注独立"))
    c["runs"].insert(0, atom("caption", "Fig", "图"))
    bib.update(anchor="Article")
    refs["runs"] = [
        atom("ref", key, mode, "1")
        for key, mode in (
            ("Intro", "text"),
            ("Intro", "number"),
            ("Intro", "page"),
            ("Note", "number"),
            ("Fig", "number"),
            ("Fig", "text"),
            ("Article", "number"),
        )
    ]
    return word.validate(m)


def test_native_fields():
    m = thesis()
    blob = write_docx(m)
    with ZipFile(BytesIO(blob)) as parts:
        assert b"footnoteRef" in parts.read("word/footnotes.xml")
        xml = parts.read("word/document.xml")
        for instr in (
            b"TOC ",
            b"REF ChIntro",
            b"REF CbIntro",
            b"REF CbArticle",
            b"PAGEREF ChIntro",
            b"SEQ ",
            b"NOTEREF CnNote",
            b"REF CfFig",
        ):
            assert instr in xml
    restored, _ = read_docx(blob)
    assert restored["page"]["h1"] == m["page"]["h1"]
    assert word.text_of(restored) == word.text_of(m)
    assert restored["blocks"][-1]["runs"] == m["blocks"][-1]["runs"]
    assert restored["blocks"][1]["anchor"] == "Intro"
    assert restored["blocks"][2]["runs"] == m["blocks"][2]["runs"]
    assert restored["blocks"][0]["runs"] == m["blocks"][0]["runs"]


def test_paper_history_and_rebase():
    base = thesis()
    local = deepcopy(base)
    local["blocks"][2]["runs"][-1] = atom("note", "Note", "更正")
    remote = deepcopy(base)
    remote["page"]["h1"] = remote["page"]["h1"].replace("宋体", "黑体")
    assert "脚注" in word.describe(base, local)
    assert "标题样式" in word.describe(base, remote)
    merged = word.rebase(base, local, remote, None)
    assert merged["page"] == remote["page"] and merged["blocks"] == local["blocks"]
    other = deepcopy(remote)
    other["page"]["h1"] = other["page"]["h1"].replace("黑体", "楷体")
    with pytest.raises(ValueError):
        word.rebase(base, other, remote, None)
    fields = merged["blocks"][-1]["runs"]
    fields.append(fields[-1])
    assert word.rebuild(merged["page"], word.tokens(merged)) == merged


@pytest.mark.parametrize(
    "data",
    [
        ["note", "Note", "重复目标"],
        ["note", "X", "a" * 801],
        ["note", "Y", "\x01"],
        ["ref", "Intro", "unknown", "1"],
        ["ref", "!", "text", "1"],
        ["caption", "X", "其他"],
        ["toc", "9", "dots", "1", "1"],
    ],
)
def test_invalid_fields(data):
    m = thesis()
    m["blocks"][-1]["runs"].append(atom(*data))
    with pytest.raises(ValueError):
        word.validate(m)


def test_invalid_style():
    m = thesis()
    style = json.loads(m["page"]["h1"])
    style[0] = '";color:red'
    m["page"]["h1"] = pack(style)
    with pytest.raises(ValueError):
        word.validate(m)
