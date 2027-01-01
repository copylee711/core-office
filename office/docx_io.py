"""Editable, explicitly scoped DOCX exchange. Never execute links or copy active parts."""

import base64
import io
import json
import re
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.enum.text import WD_LINE_SPACING as LineRule
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from lxml import etree
from PIL import Image

VML = "{urn:schemas-microsoft-com:vml}"
NUM_FORMAT = {
    "roman": "lowerRoman",
    "alpha": "lowerLetter",
    "cjk": "chineseCounting",
    "decimal": "decimal",
}
BULLETS = {"circle": "○", "square": "▪", "disc": "•"}

from .equation import read_math, write_math
from .paper_io import PaperReader, PaperWriter
from .word import PAGE, PAGE_FORMATS, RUN, require, validate

ALIGN = {
    "left": Align.LEFT,
    "center": Align.CENTER,
    "right": Align.RIGHT,
    "justify": Align.JUSTIFY,
}
MARGINS = {
    "w": "page_width",
    "h": "page_height",
    **{k: k + "_margin" for k in ("left", "right", "top", "bottom")},
}
SPACING = {
    "indent": "left_indent",
    "rightIndent": "right_indent",
    "first": "first_line_indent",
    "before": "space_before",
    "after": "space_after",
}


def _check(data, warnings):
    require(0 < len(data) <= 16_000_000)
    with ZipFile(io.BytesIO(data)) as package:
        files = package.infolist()
        require(len(files) < 1500 and sum(i.file_size for i in files) < 32_000_000)
        require(
            len(set(package.namelist())) == len(files)
            and "word/document.xml" in package.namelist()
        )
        for item in files:
            name = item.filename.lower()
            require(
                not name.startswith("/")
                and ".." not in name.split("/")
                and not item.flag_bits & 1
            )
            require(
                "vbaproject" not in name
                and "activex" not in name
                and "embeddings/" not in name
            )
            if name.endswith((".xml", ".rels")):
                raw = package.read(item)
                require(
                    b"<!DOCTYPE" not in raw.upper().replace(b"\x00", b"")
                    and b"macroenabled" not in raw.lower()
                )
                if name.endswith(".rels") and b"External" in raw:
                    warnings.add("保留支持的超链接，不请求外部资源")
        body = package.read("word/document.xml")
        if re.search(
            rb"<w:(?:moveFrom|moveTo|rPrChange|pPrChange|tblGridChange|trPrChange|tcPrChange|sectPrChange)\b",
            body,
        ):
            raise ValueError(
                "包含暂不支持的修订类型（移动、格式或表格结构修订），请先在 Word 中处理"
            )
        if re.search(
            rb"<(?:w:(?:sdt|fldChar|txbxContent|instrText|pict)|c:chart|v:shape)\b",
            body,
        ):
            warnings.add("域、文本框、图表或内容控件可能被简化或省略")


def _image(blob, width, warnings):
    with Image.open(io.BytesIO(blob), formats=["PNG", "JPEG"]) as probe:
        require(probe.width * probe.height <= 16000000)
        fmt = probe.format.lower()
        probe.verify()
    if len(blob) > 160000:
        warnings.add("较大的插图已缩小")
        with Image.open(io.BytesIO(blob), formats=["PNG", "JPEG"]) as image:
            for max_dim, quality in ((1050, 78), (720, 68)):
                image.thumbnail((max_dim, max_dim))
                result = io.BytesIO()
                image.convert("RGB").save(result, format="JPEG", quality=quality)
                blob = result.getvalue()
                fmt = "jpeg"
                if len(blob) <= 160000:
                    break
    return {
        "t": "\ufffc",
        "img": "data:image/" + fmt + ";base64," + base64.b64encode(blob).decode(),
        "width": str(min(999, max(1, width))),
    }


def _marks(run):
    marks = {}
    for key in ("bold", "italic", "underline", "strike"):
        toggle = getattr(run.font, key)
        if toggle is not None:
            marks[key] = "1" if toggle else "0"
    if run.font.superscript or run.font.subscript:
        marks["script"] = "sup" if run.font.superscript else "sub"
    if run.font.color.rgb:
        marks["color"] = "#" + str(run.font.color.rgb)
    if run.font.size:
        half_pt = round(min(149.5, max(1.0, run.font.size.pt)) * 2) / 2
        marks["size"] = f"{half_pt:g}"
    fonts = run._r.xpath("./w:rPr/w:rFonts")
    name = (fonts[0].get(qn("w:eastAsia")) if fonts else None) or run.font.name
    if name and re.fullmatch(RUN["font"], name):
        marks["font"] = name
    shades = run._r.xpath("./w:rPr/w:shd/@w:fill")
    if shades and re.fullmatch("[a-fA-F0-9]{6}", shades[0]):
        marks["fill"] = "#" + shades[0]
    elif run.font.highlight_color:
        marks["fill"] = {
            "YELLOW": "#FFFF00",
            "BRIGHT_GREEN": "#00FF00",
            "PINK": "#FF00FF",
            "TURQUOISE": "#00FFFF",
        }.get(run.font.highlight_color.name, "#FFFF00")
    return marks


FLOW = {
    "keepNext": "keep_with_next",
    "keepLines": "keep_together",
    "widow": "widow_control",
}


def _paragraph(p, warnings, numbers, paper, rev_mode="base", rev_log=None, custom_style_ids=None):
    attrs = {"anchor": paper.anchors[p._p]} if p._p in paper.anchors else {}
    style = p.style.name if p.style else ""
    raw_sid = p._p.xpath("./w:pPr/w:pStyle/@w:val")
    sid = str(raw_sid[0]) if raw_sid else ""
    heading = re.search(r"(?:Heading|标题)\s*([1-6])", style, re.IGNORECASE)
    if custom_style_ids and sid in custom_style_ids:
        attrs["style"] = sid
    elif heading:
        attrs["style"] = "h" + heading[1]
    elif style == "No Spacing":
        attrs["style"] = "compact"
    elif style in ("Quote", "Intense Quote", "引用"):
        attrs["style"] = "quote"
    elif style.startswith("List Bullet"):
        attrs["list"] = "bullet"
    elif style.startswith("List Number"):
        attrs["list"] = "number"
    elif style not in ("Normal", "", "正文", "Table Normal"):
        warnings.add("自定义样式按通用文字处理")
    num = p._p.xpath("./w:pPr/w:numPr/w:numId/@w:val")
    if num and num[0] != "0":
        info = numbers.get(num[0], ("number", None, 1))
        attrs["list"], variant = info[0], info[1]
        if variant:
            attrs["listStyle"] = variant
        else:
            warnings.add("部分编号或项目符号样式已简化")
        if attrs["list"] == "number":
            attrs["_numId"] = num[0]
            attrs["_numStart"] = str(info[2])
    p_shd = p._p.xpath("./w:pPr/w:shd/@w:fill")
    if p_shd and re.fullmatch("[a-fA-F0-9]{6}", p_shd[0]):
        attrs["shading"] = "#" + p_shd[0].upper()
    p_bdr = p._p.xpath("./w:pPr/w:pBdr")
    if p_bdr:
        sides = {
            child.tag.split("}")[-1]
            for child in p_bdr[0]
            if child.get(qn("w:val")) not in (None, "none", "nil")
        }
        if {"top", "bottom", "left", "right"} <= sides:
            attrs["border"] = "box"
        elif "bottom" in sides:
            attrs["border"] = "bottom"
        elif "left" in sides:
            attrs["border"] = "left"
    fmt = p.paragraph_format
    for key, attr in FLOW.items():
        value = getattr(fmt, attr)
        if value is not None:
            attrs[key] = "1" if value else "0"
    if fmt.page_break_before:
        attrs["break"] = "1"
    if p.alignment is not None:
        attrs["align"] = next((k for k, v in ALIGN.items() if v == p.alignment), "left")
    for k, key in SPACING.items():
        length = getattr(fmt, key)
        if length is not None:
            attrs[k] = str(
                min(999, max(-999 if k == "first" else 0, round(length.pt * 4 / 3)))
            )
    if fmt.line_spacing_rule in (LineRule.AT_LEAST, LineRule.EXACTLY) and hasattr(
        fmt.line_spacing, "pt"
    ):
        pt_val = round(min(120.0, max(6.0, fmt.line_spacing.pt)) * 2) / 2
        attrs["lineRule"] = (
            "atLeast" if fmt.line_spacing_rule == LineRule.AT_LEAST else "exact"
        )
        attrs["line"] = f"{pt_val:g}"
    elif isinstance(fmt.line_spacing, float):
        attrs["line"] = f"{min(6.0, max(0.5, round(fmt.line_spacing, 2))):g}"
    elif fmt.line_spacing:
        warnings.add("固定行距使用默认行距")
    elif p.style and isinstance(p.style.paragraph_format.line_spacing, float):
        inherited = p.style.paragraph_format.line_spacing
        if inherited != 1.5 and style == "Normal":
            attrs["line"] = f"{min(6.0, max(0.5, round(inherited, 2))):g}"
    ctx_el = p._p.find(qn("w:pPr") + "/" + qn("w:contextualSpacing"))
    if ctx_el is not None:
        cval = ctx_el.get(qn("w:val"), "1")
        attrs["contextual"] = "0" if cval in ("0", "false") else "1"
    tab_els = p._p.findall(qn("w:pPr") + "/" + qn("w:tabs") + "/" + qn("w:tab"))
    if tab_els:
        parsed_tabs = []
        for tab in tab_els[:12]:
            tval = tab.get(qn("w:val"), "left")
            if tval not in ("left", "center", "right", "decimal"):
                continue
            pos_raw = tab.get(qn("w:pos"), "")
            if not pos_raw.isdigit():
                continue
            px = max(16, min(900, round(int(pos_raw) / 15)))
            ldr = tab.get(qn("w:leader"), "none")
            if ldr not in ("none", "dot", "dash", "line"):
                ldr = "none"
            parsed_tabs.append(f"{px}:{tval}:{ldr}")
        if parsed_tabs:
            attrs["tabs"] = ";".join(parsed_tabs)
    blocks = [{**attrs, "runs": []}]

    def _cur_offset():
        return sum(len(r["t"]) for r in blocks[-1]["runs"])

    def _record_cmark(kind, cid):
        if cid is not None:
            blocks[-1].setdefault("_cmarks", []).append((kind, cid, _cur_offset()))

    def append_run(node, extra_marks=None):
        run = Run(node, p)
        marks = _marks(run)
        if extra_marks:
            marks.update(extra_marks)
        for el in node:
            if el.tag == qn("w:commentReference"):
                _record_cmark("ref", el.get(qn("w:id")))
            elif el.tag == qn("w:br") and el.get(qn("w:type")) == "page":
                blocks.append({**attrs, "break": "1", "runs": []})
            elif el.tag == qn("w:br") and el.get(qn("w:type")) == "column":
                if not blocks[-1]["runs"]:
                    blocks[-1]["colBreak"] = "1"
                else:
                    blocks.append({**attrs, "colBreak": "1", "runs": []})
            elif el.tag == qn("w:drawing"):
                try:
                    image_id = el.xpath(".//a:blip/@r:embed")[0]
                    blob = p.part.related_parts[image_id].blob
                    extent_cx = el.xpath(".//wp:extent/@cx")[0]
                    extent_cy = el.xpath(".//wp:extent/@cy")
                    w_px = round(int(extent_cx) / 9525)
                    blocks[-1]["runs"].append(_image(blob, w_px, warnings))
                    item = blocks[-1]["runs"][-1]
                    if extent_cy:
                        h_px = max(1, min(999, round(int(extent_cy[0]) / 9525)))
                        with Image.open(
                            io.BytesIO(blob), formats=["PNG", "JPEG"]
                        ) as probe:
                            expected_h = round(
                                w_px * probe.height / max(1, probe.width)
                            )
                        if abs(h_px - expected_h) > max(4, round(expected_h * 0.05)):
                            item["height"] = str(h_px)
                            item["lock"] = "0"
                    desc = el.xpath(".//wp:docPr/@descr")
                    if desc and desc[0].strip():
                        item["alt"] = " ".join(desc[0].split())[:180]
                    anchor = el.find(qn("wp:anchor"))
                    if anchor is not None:
                        behind = anchor.get("behindDoc") in ("1", "true")
                        align_el = anchor.find(
                            qn("wp:positionH") + "/" + qn("wp:align")
                        )
                        off_h_el = anchor.find(
                            qn("wp:positionH") + "/" + qn("wp:posOffset")
                        )
                        off_v_el = anchor.find(
                            qn("wp:positionV") + "/" + qn("wp:posOffset")
                        )
                        pos_v_el = anchor.find(qn("wp:positionV"))
                        if (
                            pos_v_el is not None
                            and pos_v_el.get("relativeFrom") == "page"
                        ):
                            item["imgAnchor"] = "page"
                        align_h = (
                            align_el.text
                            if align_el is not None and align_el.text
                            else ""
                        )
                        off_h = (
                            off_h_el.text
                            if off_h_el is not None and off_h_el.text
                            else ""
                        )
                        off_v = (
                            off_v_el.text
                            if off_v_el is not None and off_v_el.text
                            else ""
                        )
                        px_val = (
                            round(int(off_h) / 9525)
                            if off_h.lstrip("-").isdigit()
                            else 0
                        )
                        py_val = (
                            round(int(off_v) / 9525)
                            if off_v.lstrip("-").isdigit()
                            else 0
                        )
                        px_val = max(-1200, min(1200, px_val))
                        py_val = max(-1200, min(1200, py_val))
                        if align_h in ("left", "center", "right"):
                            item["imgAlign"] = str(align_h)
                        if anchor.find(qn("wp:wrapNone")) is not None:
                            item["wrap"] = "behind" if behind else "front"
                        elif anchor.find(qn("wp:wrapTopAndBottom")) is not None:
                            item["wrap"] = "block"
                        elif (
                            anchor.find(qn("wp:wrapSquare")) is not None
                            or anchor.find(qn("wp:wrapTight")) is not None
                        ):
                            if align_h in ("left", "right"):
                                item["wrap"] = str(align_h)
                            else:
                                item["wrap"] = "right" if px_val > 220 else "left"
                        if px_val:
                            item["px"] = str(px_val)
                        if py_val:
                            item["py"] = str(py_val)
                    rot_attr = el.xpath(".//pic:spPr/a:xfrm/@rot")
                    if rot_attr and rot_attr[0].lstrip("-").isdigit():
                        deg = round(int(rot_attr[0]) / 60000) % 360
                        if deg:
                            item["rot"] = str(deg)
                    src_rect = el.xpath(".//pic:blipFill/a:srcRect")
                    if src_rect:
                        sr = src_rect[0]
                        ct = max(0, min(89, round(int(sr.get("t", "0")) / 1000)))
                        cr = max(0, min(89, round(int(sr.get("r", "0")) / 1000)))
                        cb = max(0, min(89, round(int(sr.get("b", "0")) / 1000)))
                        cl = max(0, min(89, round(int(sr.get("l", "0")) / 1000)))
                        if any((ct, cr, cb, cl)) and ct + cb < 90 and cl + cr < 90:
                            item["crop"] = f"{ct},{cr},{cb},{cl}"
                    ln_els = el.xpath(".//pic:spPr/a:ln")
                    if ln_els:
                        ln = ln_els[0]
                        clr_el = ln.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
                        clr_val = clr_el.get("val") if clr_el is not None else ""
                        if clr_val and re.fullmatch("[0-9a-fA-F]{6}", clr_val):
                            lw = ln.get("w")
                            bw = (
                                max(1, min(6, round(int(lw) / 12700)))
                                if lw and lw.isdigit()
                                else 1
                            )
                            item["imgBorder"] = f"#{clr_val.upper()}:{bw}"
                    alpha = el.xpath(".//a:blip/a:alphaModFix/@amt")
                    if alpha and alpha[0].isdigit():
                        tr_pct = round(100 - int(alpha[0]) / 1000)
                        if 1 <= tr_pct <= 95:
                            item["transp"] = str(tr_pct)
                except (
                    KeyError,
                    IndexError,
                    ValueError,
                    OSError,
                    Image.DecompressionBombError,
                ):
                    warnings.add("部分图片或绘图不支持，已省略")
            elif el.tag in (
                qn("w:t"),
                qn("w:delText"),
                qn("w:tab"),
                qn("w:br"),
                qn("w:cr"),
            ):
                text = (
                    el.text
                    if el.tag in (qn("w:t"), qn("w:delText"))
                    else "\t"
                    if el.tag == qn("w:tab")
                    else "\n"
                )
                if text:
                    text = re.sub(
                        r"[\x00-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]",
                        "",
                        text.replace("\r\n", "\n").replace("\r", "\n"),
                    )
                if text:
                    runs = blocks[-1]["runs"]
                    if (
                        runs
                        and {k: v for k, v in runs[-1].items() if k != "t"} == marks
                    ):
                        runs[-1]["t"] += text
                    else:
                        runs.append({"t": text, **marks})

    for node in p._p.xpath(
        "./w:r|./w:fldSimple|./w:hyperlink|./w:ins|./w:del|./m:oMath|./m:oMathPara|./w:bookmarkStart|./w:commentRangeStart|./w:commentRangeEnd"
    ):
        if node.tag == qn("w:commentRangeStart"):
            _record_cmark("start", node.get(qn("w:id")))
            continue
        if node.tag == qn("w:commentRangeEnd"):
            _record_cmark("end", node.get(qn("w:id")))
            continue
        if node in paper.fields:
            if paper.fields[node]:
                blocks[-1]["runs"].append(paper.fields[node])
            continue
        if node.tag == qn("w:bookmarkStart"):
            continue
        if node.tag == qn("w:fldSimple"):
            for child in node.findall(qn("w:r")):
                append_run(child)
            continue
        if node.tag in (qn("w:ins"), qn("w:del")):
            is_ins = node.tag == qn("w:ins")
            author = (node.get(qn("w:author")) or "外部作者")[:80]
            date = (node.get(qn("w:date")) or "")[:40]
            rev_text = "".join(
                t.text or ""
                for t in node.iter()
                if t.tag in (qn("w:t"), qn("w:delText"))
            )
            if rev_log is not None and rev_text:
                rev_log.append(
                    {
                        "kind": "ins" if is_ins else "del",
                        "author": author,
                        "date": date,
                        "text": rev_text[:400],
                    }
                )
            include = (rev_mode == "revised" and is_ins) or (
                rev_mode == "base" and not is_ins
            )
            if include:
                for child in node:
                    if child.tag in (qn("m:oMath"), qn("m:oMathPara")):
                        for math in child.iter(qn("m:oMath")):
                            try:
                                blocks[-1]["runs"].append(read_math(math))
                            except ValueError:
                                warnings.add("部分公式结构不支持，已保留可读取的文字")
                    elif child.tag == qn("w:hyperlink"):
                        for r_child in child.findall(qn("w:r")):
                            append_run(r_child)
                    elif child.tag == qn("w:r"):
                        append_run(child)
            continue
        if node.tag in (qn("m:oMath"), qn("m:oMathPara")):
            for math in node.iter(qn("m:oMath")):
                try:
                    blocks[-1]["runs"].append(read_math(math))
                except ValueError:
                    warnings.add("部分公式结构不支持，已保留可读取的文字")
                    txt = "".join(t.text or "" for t in math.iter(qn("m:t")))
                    if txt:
                        blocks[-1]["runs"].append({"t": txt})
            continue
        if node.tag == qn("w:hyperlink"):
            rid = node.get(qn("r:id"))
            rel = p.part.rels.get(rid) if rid else None
            url = (
                rel.target_ref
                if rel
                and rel.is_external
                and re.fullmatch(RUN["link"], rel.target_ref or "")
                else None
            )
            extra = {"link": url} if url else None
            for child in node.xpath("./w:r"):
                append_run(child, extra)
        else:
            append_run(node)
    return blocks


def _footer_text(paragraph):
    # After Word saves a PAGE field the last computed number is also in a w:t.
    # Keep surrounding literals, but never turn that transient result into text.
    result = []
    fields = []
    for node in paragraph._p.iter():
        if node.tag == qn("w:fldChar"):
            kind = node.get(qn("w:fldCharType"))
            if kind == "begin":
                fields.append("")
            elif kind == "end" and fields:
                fields.pop()
        elif node.tag == qn("w:instrText") and fields:
            fields[-1] += node.text or ""
        elif node.tag == qn("w:t"):
            if any(
                re.match(r"^\s*(?:PAGE|NUMPAGES)\b", s, re.IGNORECASE) for s in fields
            ):
                continue
            if any(
                re.match(
                    r"^\s*(?:PAGE|NUMPAGES)\b", f.get(qn("w:instr"), ""), re.IGNORECASE
                )
                for f in node.iterancestors(qn("w:fldSimple"))
            ):
                continue
            result.append(node.text or "")
    return "".join(result).strip()


def _read_comments_parts(doc):
    raw_comments = {}
    resolved_para_ids = set()
    W14_PARA_ID = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
    W15_PARA_ID = "{http://schemas.microsoft.com/office/word/2012/wordml}paraId"
    W15_DONE = "{http://schemas.microsoft.com/office/word/2012/wordml}done"
    for rel in doc.part.rels.values():
        if rel.is_external:
            continue
        if rel.reltype.endswith("/commentsExtended"):
            try:
                root = etree.fromstring(
                    rel.target_part.blob,
                    etree.XMLParser(resolve_entities=False, no_network=True),
                )
                for ex in root:
                    pid = ex.get(W15_PARA_ID)
                    if pid and ex.get(W15_DONE) in ("1", "true"):
                        resolved_para_ids.add(pid)
            except etree.XMLSyntaxError:
                pass
    for rel in doc.part.rels.values():
        if rel.is_external:
            continue
        if rel.reltype.endswith("/comments"):
            try:
                root = etree.fromstring(
                    rel.target_part.blob,
                    etree.XMLParser(resolve_entities=False, no_network=True),
                )
            except etree.XMLSyntaxError:
                continue
            for c_el in root.findall(qn("w:comment")):
                cid = c_el.get(qn("w:id"))
                if cid is None:
                    continue
                author = re.sub(
                    r"[\x00-\x1f]", "", (c_el.get(qn("w:author")) or "外部作者")
                ).strip()[:80] or "外部作者"
                date = (c_el.get(qn("w:date")) or "")[:40]
                paras = c_el.findall(qn("w:p"))
                main_lines = []
                replies = []
                done = False
                for p_el in paras:
                    pid = p_el.get(W14_PARA_ID)
                    if pid and pid in resolved_para_ids:
                        done = True
                    line = "".join(t.text or "" for t in p_el.iter(qn("w:t")))
                    line = re.sub(r"[\x00-\x08\x0b-\x1f]", "", line).strip()
                    if not line:
                        continue
                    rep = re.fullmatch(r"\[回复 · ([^\]]{1,80})\]\s*(.+)", line)
                    if rep and main_lines:
                        replies.append(
                            {
                                "name": rep[1].strip()[:80],
                                "text": rep[2].strip()[:1800],
                            }
                        )
                    else:
                        main_lines.append(line)
                text = "\n".join(main_lines).strip()[:2000]
                if not text:
                    continue
                raw_comments[cid] = {
                    "id": cid,
                    "author": author,
                    "date": date,
                    "text": text,
                    "resolved": done,
                    "replies": replies[:50],
                }
    return raw_comments


def read_docx(data, revisions_out=None, rev_mode="base", comments_out=None):
    warnings = set()
    _check(data, warnings)
    doc = Document(io.BytesIO(data))
    rev_log = []
    raw_comments = _read_comments_parts(doc) if rev_mode == "base" else {}
    page = PAGE.copy()
    bg = doc._element.xpath("./w:background/@w:color")
    if bg and re.fullmatch("[0-9a-fA-F]{6}", bg[0]):
        page["bg"] = "#" + bg[0]
    if len(doc.sections) > 1:
        extra_sections = []
        for sec in doc.sections[1:21]:
            scfg = {}
            if sec.page_width and sec.page_height:
                sw = min(2400, max(360, round(sec.page_width.pt * 4 / 3)))
                sh = min(2400, max(360, round(sec.page_height.pt * 4 / 3)))
                if sw != page["w"] or sh != page["h"]:
                    scfg["w"] = sw
                    scfg["h"] = sh
            s_cols = sec._sectPr.find(qn("w:cols"))
            if s_cols is not None:
                s_num = s_cols.get(qn("w:num"), "")
                s_eq = s_cols.get(qn("w:equalWidth"), "1")
                s_children = s_cols.findall(qn("w:col"))
                if s_eq in ("0", "false") and len(s_children) == 2:
                    w1 = int(s_children[0].get(qn("w:w"), "0") or "0")
                    w2 = int(s_children[1].get(qn("w:w"), "0") or "0")
                    scfg["cols"] = "left" if w1 < w2 else ("right" if w1 > w2 else "2")
                elif s_num in ("1", "2", "3"):
                    scfg["cols"] = str(s_num)
                if s_cols.get(qn("w:sep")) in ("1", "true"):
                    scfg["colRule"] = "1"
            linked = (
                sec.header.is_linked_to_previous
                and sec.footer.is_linked_to_previous
            )
            scfg["linkHeader"] = "1" if linked else "0"
            if not linked:
                for part, key in ((sec.header, "header"), (sec.footer, "footer")):
                    lines = [t for para in part.paragraphs if (t := _footer_text(para))]
                    if lines:
                        scfg[key] = re.sub(r"[\x00-\x1f]", "", " ".join(lines))[:200]
            s_pgnum = sec._sectPr.find(qn("w:pgNumType"))
            if s_pgnum is not None:
                s_fmt = s_pgnum.get(qn("w:fmt"))
                s_start = s_pgnum.get(qn("w:start"))
                if s_fmt and (s_fmt in PAGE_FORMATS or s_fmt == "decimal"):
                    scfg["pageFormat"] = s_fmt
                if s_start and re.fullmatch(r"[1-9][0-9]{0,4}", s_start) and int(s_start) <= 32767:
                    scfg["pageStart"] = s_start
            extra_sections.append(scfg)
        if extra_sections:
            page["sections"] = json.dumps(
                extra_sections, ensure_ascii=False, separators=(",", ":")
            )
    if doc.sections:
        for k, key in MARGINS.items():
            length = getattr(doc.sections[0], key)
            if length is not None:
                px = round(length.pt * 4 / 3)
                if not 0 <= px <= 2400:
                    warnings.add("超出范围的页面尺寸已按默认范围调整")
                    px = min(2400, max(0, px))
                page[k] = px
        if (
            page["w"] - page["left"] - page["right"] < 200
            or page["h"] - page["top"] - page["bottom"] < 240
        ):
            warnings.add("异常页边距已恢复为标准页面设置")
            page = PAGE.copy()
        sec0 = doc.sections[0]
        cols_el = sec0._sectPr.find(qn("w:cols"))
        if cols_el is not None:
            num_val = cols_el.get(qn("w:num"), "")
            eq_val = cols_el.get(qn("w:equalWidth"), "1")
            col_children = cols_el.findall(qn("w:col"))
            if eq_val in ("0", "false") and len(col_children) == 2:
                w1 = int(col_children[0].get(qn("w:w"), "0") or "0")
                w2 = int(col_children[1].get(qn("w:w"), "0") or "0")
                if w1 and w2 and w1 < w2:
                    page["cols"] = "left"
                elif w1 and w2 and w1 > w2:
                    page["cols"] = "right"
                else:
                    page["cols"] = "2"
            elif num_val in ("2", "3"):
                page["cols"] = str(num_val)
            sp_val = cols_el.get(qn("w:space"), "")
            if sp_val.isdigit():
                gap_px = round(int(sp_val) / 15)
                if 12 <= gap_px <= 120 and gap_px != 28 and page.get("cols"):
                    page["colGap"] = str(gap_px)
            if cols_el.get(qn("w:sep")) in ("1", "true"):
                page["colRule"] = "1"
        dts = doc.settings.element.find(qn("w:defaultTabStop"))
        if dts is not None and (dts.get(qn("w:val")) or "").isdigit():
            ts_px = round(int(dts.get(qn("w:val"))) / 15)
            if 16 <= ts_px <= 240 and ts_px != 48:
                page["tabStop"] = str(ts_px)
        for tag, fmt_key, start_key in (
            ("footnotePr", "fnFmt", "fnStart"),
            ("endnotePr", "enFmt", "enStart"),
        ):
            npr = doc.settings.element.find(qn("w:" + tag))
            if npr is not None:
                nf = npr.find(qn("w:numFmt"))
                ns = npr.find(qn("w:numStart"))
                if nf is not None and nf.get(qn("w:val")) in (
                    "decimal",
                    "lowerRoman",
                    "upperRoman",
                    "lowerLetter",
                ):
                    page[fmt_key] = nf.get(qn("w:val"))
                if ns is not None and (ns.get(qn("w:val")) or "").isdigit():
                    sv = int(ns.get(qn("w:val")))
                    if 1 <= sv <= 999:
                        page[start_key] = str(sv)
        for dv in doc.settings.element.findall(qn("w:docVars") + "/" + qn("w:docVar")):
            dname = dv.get(qn("w:name"))
            dval = dv.get(qn("w:val"), "")
            if dname == "coHeadingNum" and dval in ("decimal", "chapter", "roman"):
                page["headingNum"] = dval
            elif dname == "coCiteStyle" and dval in ("author-year", "numeric"):
                page["citeStyle"] = dval
        custom_styles = []
        custom_style_ids = set()
        for st_el in doc.styles.element.findall(qn("w:style")):
            sid = st_el.get(qn("w:styleId"), "")
            if not re.fullmatch(r"cs_[a-z0-9]{1,12}", sid):
                continue
            name_el = st_el.find(qn("w:name"))
            cname = (name_el.get(qn("w:val")) if name_el is not None else "") or sid
            cs = {"id": sid, "name": cname[:40]}
            rpr = st_el.find(qn("w:rPr"))
            if rpr is not None:
                rfonts = rpr.find(qn("w:rFonts"))
                if rfonts is not None:
                    fn = rfonts.get(qn("w:eastAsia")) or rfonts.get(qn("w:ascii"))
                    if fn and re.fullmatch(RUN["font"], fn):
                        cs["font"] = fn
                sz = rpr.find(qn("w:sz"))
                if sz is not None and (sz.get(qn("w:val")) or "").isdigit():
                    cs["size"] = f"{round(int(sz.get(qn('w:val'))) / 2, 1):g}"
                clr = rpr.find(qn("w:color"))
                if clr is not None and re.fullmatch("[0-9a-fA-F]{6}", clr.get(qn("w:val"), "")):
                    cs["color"] = "#" + clr.get(qn("w:val")).lower()
                if rpr.find(qn("w:b")) is not None:
                    cs["bold"] = "1"
                if rpr.find(qn("w:i")) is not None:
                    cs["italic"] = "1"
            ppr = st_el.find(qn("w:pPr"))
            if ppr is not None:
                jc = ppr.find(qn("w:jc"))
                if jc is not None and jc.get(qn("w:val")) in ("left", "center", "right", "justify"):
                    cs["align"] = jc.get(qn("w:val"))
                sp = ppr.find(qn("w:spacing"))
                if sp is not None:
                    if (sp.get(qn("w:before")) or "").isdigit():
                        cs["before"] = str(min(120, round(int(sp.get(qn("w:before"))) / 20)))
                    if (sp.get(qn("w:after")) or "").isdigit():
                        cs["after"] = str(min(120, round(int(sp.get(qn("w:after"))) / 20)))
                    if (sp.get(qn("w:line")) or "").isdigit():
                        lv = round(int(sp.get(qn("w:line"))) / 240, 2)
                        if f"{lv:g}" in ("1", "1.15", "1.5", "2"):
                            cs["line"] = f"{lv:g}"
                ind = ppr.find(qn("w:ind"))
                if ind is not None and (ind.get(qn("w:left")) or "").isdigit():
                    cs["indent"] = str(min(120, round(int(ind.get(qn("w:left"))) / 20)))
            custom_styles.append(cs)
            custom_style_ids.add(sid)
        if custom_styles:
            page["customStyles"] = json.dumps(
                custom_styles[:16], ensure_ascii=False, separators=(",", ":")
            )
        for path in sec0.header._element.iter(VML + "textpath"):
            text = path.get("string")
            if text:
                page["watermark"] = text[:40]
                if len(text) > 40:
                    warnings.add("水印仅保留前 40 字")
                break
        for part, key, edge in [
            (sec0.header, "header", "top"),
            (sec0.footer, "footer", "bottom"),
        ]:
            lines = []
            for para in part.paragraphs:
                fields = para._p.xpath(
                    ".//w:fldSimple/@w:instr | .//w:instrText/text()"
                )
                codes = {f.strip().split()[0].upper() for f in fields if f.strip()}
                text = _footer_text(para)
                if "PAGE" in codes:
                    if page.get("pageNum"):
                        warnings.add("多处页码仅保留首个位置")
                    else:
                        # Word removes explicit left alignment on a standalone
                        # field paragraph. Keep the old inline footer fallback.
                        alignment = para.alignment
                        if alignment is None and para.style is not None:
                            alignment = para.style.paragraph_format.alignment
                        side = {
                            Align.RIGHT: "right",
                            Align.LEFT: "left",
                            Align.CENTER: "center",
                        }.get(alignment, "left" if text in ("", "/") else "center")
                        page["pageNum"] = edge + "-" + side
                        if "NUMPAGES" in codes:
                            page["pageTotal"] = "1"
                    if "NUMPAGES" in codes and text == "/":
                        text = ""
                if text:
                    lines.append(text)
            if lines:
                page[key] = re.sub(r"[\x00-\x1f]", "", " ".join(lines))[:200]
        if sec0.different_first_page_header_footer:
            page["diffFirst"] = "1"
            for part, key in (
                (sec0.first_page_header, "headerFirst"),
                (sec0.first_page_footer, "footerFirst"),
            ):
                lines = [t for para in part.paragraphs if (t := _footer_text(para))]
                if lines:
                    page[key] = re.sub(r"[\x00-\x1f]", "", " ".join(lines))[:200]
        if doc.settings.odd_and_even_pages_header_footer:
            page["diffOddEven"] = "1"
            for part, key in (
                (sec0.even_page_header, "headerEven"),
                (sec0.even_page_footer, "footerEven"),
            ):
                lines = [t for para in part.paragraphs if (t := _footer_text(para))]
                if lines:
                    page[key] = re.sub(r"[\x00-\x1f]", "", " ".join(lines))[:200]
        pgnum = sec0._sectPr.find(qn("w:pgNumType"))
        if pgnum is not None:
            fmt = pgnum.get(qn("w:fmt"), "decimal")
            start = pgnum.get(qn("w:start"))
            if fmt in PAGE_FORMATS:
                page["pageFormat"] = fmt
            elif fmt != "decimal":
                warnings.add("不支持的页码格式已改用十进制")
            if start:
                if re.fullmatch(r"[1-9][0-9]{0,4}", start) and int(start) <= 32767:
                    page["pageStart"] = start
                else:
                    warnings.add("超出范围的页码起始值已恢复默认")
    paper = PaperReader(doc, page, ALIGN, warnings)
    numbers = {}
    parts = doc.part.rels.values()
    for rel in parts:
        if rel.reltype.endswith("/numbering") and not rel.is_external:
            root = rel.target_part.element
            formats = {}
            for abstract in root.findall(qn("w:abstractNum")):
                fmt = abstract.find(".//" + qn("w:numFmt"))
                if fmt is not None:
                    kind = fmt.get(qn("w:val"))
                    label = abstract.find(".//" + qn("w:lvlText"))
                    glyph = label.get(qn("w:val")) if label is not None else ""
                    options = BULLETS if kind == "bullet" else NUM_FORMAT
                    style = next(
                        (
                            k
                            for k, v in options.items()
                            if v == (glyph if kind == "bullet" else kind)
                        ),
                        None,
                    )
                    start_el = abstract.find(".//" + qn("w:start"))
                    start_val = (
                        int(start_el.get(qn("w:val")))
                        if start_el is not None
                        and (start_el.get(qn("w:val")) or "").isdigit()
                        else 1
                    )
                    formats[abstract.get(qn("w:abstractNumId"))] = (
                        "bullet" if kind == "bullet" else "number",
                        style,
                        max(1, min(9999, start_val)),
                    )
            for num in root.findall(qn("w:num")):
                aid = num.find(qn("w:abstractNumId"))
                if aid is not None:
                    base_kind, base_style, base_start = formats.get(
                        aid.get(qn("w:val")), ("number", None, 1)
                    )
                    ov = num.find(
                        qn("w:lvlOverride") + "/" + qn("w:startOverride")
                    )
                    if ov is not None and (ov.get(qn("w:val")) or "").isdigit():
                        base_start = max(1, min(9999, int(ov.get(qn("w:val")))))
                    numbers[num.get(qn("w:numId"))] = (
                        base_kind,
                        base_style,
                        base_start,
                    )
    blocks = []
    next_sec_break = None
    sec_cursor = 0
    for el in doc.iter_inner_content():
        if isinstance(el, Table):
            require(
                0 < len(el.columns) <= 16 and len(el.rows) * len(el.columns) <= 2000
            )
            if el._tbl.xpath(".//w:tbl"):
                raise ValueError("暂不支持嵌套表格，原稿未修改")
            table_rows = []
            raw_widths = []
            tbl_fit = None
            tbl_pr = el._tbl.find(qn("w:tblPr"))
            if tbl_pr is not None:
                lay_el = tbl_pr.find(qn("w:tblLayout"))
                w_el = tbl_pr.find(qn("w:tblW"))
                lay_type = lay_el.get(qn("w:type")) if lay_el is not None else ""
                w_type = w_el.get(qn("w:type")) if w_el is not None else ""
                if lay_type == "fixed":
                    tbl_fit = "fixed"
                elif lay_type == "autofit" and w_type == "auto":
                    tbl_fit = "content"
                elif lay_type == "autofit" and w_type == "pct":
                    tbl_fit = "window"
            for r_tr_idx, tr in enumerate(el._tbl.findall(qn("w:tr"))):
                tcs = tr.findall(qn("w:tc"))
                if not tcs:
                    continue
                tr_h_el = tr.find(qn("w:trPr") + "/" + qn("w:trHeight"))
                is_tbl_header = (
                    tr.find(qn("w:trPr") + "/" + qn("w:tblHeader")) is not None
                )
                row_h = None
                if tr_h_el is not None:
                    h_val = tr_h_el.get(qn("w:val"))
                    if h_val and h_val.isdigit():
                        row_h = max(20, min(600, round(int(h_val) / 15)))
                row_blocks = []
                offset = 0
                for i, tc in enumerate(tcs, 1):
                    gs = tc.xpath("./w:tcPr/w:gridSpan/@w:val")
                    span = int(gs[0]) if gs and gs[0].isdigit() else 1
                    vm_els = tc.findall(qn("w:tcPr") + "/" + qn("w:vMerge"))
                    vmerge = None
                    if vm_els:
                        vval = vm_els[0].get(qn("w:val"))
                        vmerge = "restart" if vval == "restart" else "continue"
                    tc_w_el = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
                    w_px = None
                    if (
                        tc_w_el is not None
                        and tc_w_el.get(qn("w:type"), "dxa") == "dxa"
                        and (tc_w_el.get(qn("w:w")) or "").isdigit()
                    ):
                        raw_w = round(int(tc_w_el.get(qn("w:w"))) / 15)
                        if 30 <= raw_w <= 800:
                            w_px = raw_w
                    cell_attrs = {}
                    if span > 1:
                        cell_attrs["span"] = str(span)
                    if vmerge:
                        cell_attrs["vmerge"] = vmerge
                    if i == 1 and row_h is not None:
                        cell_attrs["rowH"] = str(row_h)
                    if i == 1 and is_tbl_header:
                        cell_attrs["tblHeader"] = "1"
                    if i == 1 and r_tr_idx == 0 and tbl_fit:
                        cell_attrs["tblFit"] = tbl_fit
                    runs = []
                    cell_cmarks = []
                    if vmerge != "continue":
                        p_els = tc.findall(qn("w:p"))
                        for j, p_el in enumerate(p_els):
                            if j:
                                if runs and set(runs[-1].keys()) == {"t"}:
                                    runs[-1]["t"] += "\n"
                                else:
                                    runs.append({"t": "\n"})
                            base_cell_off = sum(len(r["t"]) for r in runs)
                            parts = _paragraph(
                                Paragraph(p_el, el),
                                warnings,
                                numbers,
                                paper,
                                rev_mode=rev_mode,
                                rev_log=rev_log,
                                custom_style_ids=custom_style_ids,
                            )
                            if j == 0 and parts:
                                for k in ("align", "line", "shading", *FLOW):
                                    if k in parts[0]:
                                        cell_attrs[k] = parts[0][k]
                            part_off = base_cell_off
                            for part in parts:
                                for mk_kind, mk_cid, mk_pos in part.pop("_cmarks", ()):
                                    cell_cmarks.append((mk_kind, mk_cid, part_off + mk_pos))
                                for r in part["runs"]:
                                    part_off += len(r["t"])
                                    if (
                                        runs
                                        and "img" not in r
                                        and "math" not in r
                                        and "cite" not in r
                                        and "paper" not in r
                                        and "img" not in runs[-1]
                                        and "math" not in runs[-1]
                                        and "cite" not in runs[-1]
                                        and "paper" not in runs[-1]
                                        and {
                                            k: v
                                            for k, v in runs[-1].items()
                                            if k != "t"
                                        }
                                        == {k: v for k, v in r.items() if k != "t"}
                                    ):
                                        runs[-1]["t"] += r["t"]
                                    else:
                                        runs.append(r)
                    blk = {**cell_attrs, "cell": f"{i}/{len(tcs)}", "runs": runs}
                    if cell_cmarks:
                        blk["_cmarks"] = cell_cmarks
                    if w_px is not None:
                        raw_widths.append((blk, w_px, span))
                    row_blocks.append((offset, span, blk))
                    offset += span
                table_rows.append(row_blocks)
            if raw_widths:
                per_col = [w / max(1, sp) for _, w, sp in raw_widths]
                if max(per_col) - min(per_col) > 6:
                    for blk, w_px, _ in raw_widths:
                        blk["colW"] = str(w_px)
            # Clean up any lone vmerge="restart" that has no matching continue below,
            # or orphan continue without an active origin above.
            for r_idx, row_blocks in enumerate(table_rows):
                next_map = (
                    {(off, sp): b for off, sp, b in table_rows[r_idx + 1]}
                    if r_idx + 1 < len(table_rows)
                    else {}
                )
                prev_map = (
                    {(off, sp): b for off, sp, b in table_rows[r_idx - 1]}
                    if r_idx > 0
                    else {}
                )
                for off, sp, b in row_blocks:
                    vm = b.get("vmerge")
                    if vm == "restart":
                        below = next_map.get((off, sp))
                        if not below or below.get("vmerge") != "continue":
                            b.pop("vmerge", None)
                    elif vm == "continue":
                        above = prev_map.get((off, sp))
                        if not above or above.get("vmerge") not in (
                            "restart",
                            "continue",
                        ):
                            b.pop("vmerge", None)
                for _, _, b in row_blocks:
                    blocks.append(b)
        elif el._p not in paper.skip:
            parsed = _paragraph(
                el,
                warnings,
                numbers,
                paper,
                rev_mode=rev_mode,
                rev_log=rev_log,
                custom_style_ids=custom_style_ids,
            )
            if next_sec_break and parsed:
                parsed[0]["secBreak"] = next_sec_break
                next_sec_break = None
            blocks.extend(parsed)
            if el._p.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
                sec_cursor += 1
                next_sec = (
                    doc.sections[sec_cursor]
                    if sec_cursor < len(doc.sections)
                    else None
                )
                if (
                    next_sec is not None
                    and next_sec.start_type == WD_SECTION.CONTINUOUS
                ):
                    next_sec_break = "continuous"
                else:
                    next_sec_break = "nextPage"
        require(len(blocks) <= 3000)
    if not blocks:
        blocks = [{"runs": []}]
    prev_num_id = None
    prev_list_style = None
    c_starts = {}
    c_ends = {}
    c_refs = set()
    flat_cursor = 0
    for blk in blocks:
        nid = blk.pop("_numId", None)
        nstart = blk.pop("_numStart", None)
        for mk_kind, mk_cid, mk_pos in blk.pop("_cmarks", ()):
            abs_pos = flat_cursor + mk_pos
            if mk_kind == "start":
                c_starts.setdefault(mk_cid, abs_pos)
            elif mk_kind == "end":
                c_ends[mk_cid] = abs_pos
            elif mk_kind == "ref":
                c_refs.add(mk_cid)
        flat_cursor += sum(len(r["t"]) for r in blk["runs"]) + 1
        if blk.get("list") == "number" and nid:
            cur_style = blk.get("listStyle") or "decimal"
            if nid != prev_num_id and (
                (nstart and nstart != "1")
                or (prev_num_id is not None and cur_style == prev_list_style)
            ):
                blk["listStart"] = nstart or "1"
            prev_num_id = nid
            prev_list_style = cur_style
        else:
            prev_num_id = None
            prev_list_style = None
    imported_comments = []
    if raw_comments:
        body_text = "\n".join("".join(r["t"] for r in b["runs"]) for b in blocks)
        seen_cids = list(
            dict.fromkeys([*c_starts.keys(), *c_ends.keys(), *c_refs, *raw_comments.keys()])
        )
        for cid in seen_cids:
            info = raw_comments.get(cid)
            if not info:
                continue
            item = {
                "author": info["author"],
                "date": info["date"],
                "text": info["text"],
                "resolved": info["resolved"],
                "replies": info["replies"],
            }
            st = c_starts.get(cid)
            en = c_ends.get(cid)
            if (
                st is not None
                and en is not None
                and 0 <= st < en <= len(body_text)
            ):
                item["anchor"] = {
                    "start": st,
                    "end": en,
                    "quote": body_text[st:en][:160],
                }
            imported_comments.append(item)
        if imported_comments:
            c_authors = "、".join(
                dict.fromkeys(c["author"] for c in imported_comments)
            )[:80]
            warnings.add(
                f"检测到 {len(imported_comments)} 条外部批注（来自 {c_authors}），导入后将保留在讨论面板中，外部作者仅作来源记录"
            )
            if comments_out is not None:
                comments_out.extend(imported_comments)
    if rev_log:
        authors = "、".join(dict.fromkeys(item["author"] for item in rev_log))[:80]
        warnings.add(
            f"检测到 {len(rev_log)} 处外部修订（来自 {authors}），导入后将作为待处理建议保留，外部作者仅作来源记录"
        )
        if revisions_out is not None:
            revisions_out.extend(rev_log)
    return validate({"page": page, "blocks": blocks}), sorted(warnings)


def read_docx_with_revisions(data, comments_out=None):
    """Return (base_model, warnings, revised_model_or_none, revisions_list)."""
    revs = []
    base_model, warnings = read_docx(
        data, revisions_out=revs, rev_mode="base", comments_out=comments_out
    )
    if not revs:
        return base_model, warnings, None, []
    revised_model, _ = read_docx(data, rev_mode="revised")
    return base_model, warnings, revised_model, revs


def _run(p, r, cite_ctx=None):
    if "math" in r:
        p._p.append(write_math(r["math"]))
        return
    if "cite" in r:
        author, _, year, _ = json.loads(r["cite"])
        if cite_ctx and cite_ctx.get("style") == "numeric":
            order = cite_ctx["order"]
            if r["cite"] not in order:
                order[r["cite"]] = len(order) + 1
            p.add_run(f"[{order[r['cite']]}]")
        else:
            p.add_run(f"（{author}，{year}）")
        return
    if "link" in r and "img" not in r:
        rid = p.part.relate_to(r["link"], RT.HYPERLINK, is_external=True)
        hl = OxmlElement("w:hyperlink")
        hl.set(qn("r:id"), rid)
        run = p.add_run()
        run.text = r["t"]
        for k in ("bold", "italic", "underline", "strike"):
            if k in r:
                setattr(run.font, k, r[k] == "1")
        if "underline" not in r:
            run.font.underline = True
        if "color" in r:
            run.font.color.rgb = RGBColor.from_string(r["color"][1:])
        else:
            run.font.color.rgb = RGBColor.from_string("1155CC")
        if "font" in r:
            run.font.name = r["font"]
            run._r.rPr.rFonts.set(qn("w:eastAsia"), r["font"])
        if "size" in r:
            run.font.size = Pt(float(r["size"]))
        p._p.remove(run._r)
        hl.append(run._r)
        p._p.append(hl)
        return
    run = p.add_run()
    if "img" in r:
        add_kw = {"width": Pt(int(r.get("width", 300)) * 0.75)}
        if r.get("height") and r.get("lock") == "0":
            add_kw["height"] = Pt(int(r["height"]) * 0.75)
        pic = run.add_picture(
            io.BytesIO(base64.b64decode(r["img"].split(",")[1])),
            **add_kw,
        )
        inline = pic._inline
        if r.get("alt"):
            inline.docPr.set("descr", r["alt"])
        if r.get("rot") and int(r["rot"]):
            xfrm = inline.xpath(".//pic:spPr/a:xfrm")
            if xfrm:
                xfrm[0].set("rot", str((int(r["rot"]) % 360) * 60000))
        if r.get("crop"):
            ct, cr, cb, cl = map(int, r["crop"].split(","))
            if any((ct, cr, cb, cl)):
                blip_fill = inline.xpath(".//pic:blipFill")
                if blip_fill:
                    sr = OxmlElement("a:srcRect")
                    if ct:
                        sr.set("t", str(ct * 1000))
                    if cr:
                        sr.set("r", str(cr * 1000))
                    if cb:
                        sr.set("b", str(cb * 1000))
                    if cl:
                        sr.set("l", str(cl * 1000))
                    blip_fill[0].insert(1, sr)
        if r.get("imgBorder"):
            bcol, bw = r["imgBorder"].split(":")
            sp_pr = inline.xpath(".//pic:spPr")
            if sp_pr:
                ln = OxmlElement("a:ln")
                ln.set("w", str(int(bw) * 12700))
                sf = OxmlElement("a:solidFill")
                clr = OxmlElement("a:srgbClr")
                clr.set("val", bcol[1:].upper())
                sf.append(clr)
                ln.append(sf)
                sp_pr[0].append(ln)
        if r.get("transp"):
            blip_els = inline.xpath(".//a:blip")
            if blip_els:
                amf = OxmlElement("a:alphaModFix")
                amf.set("amt", str((100 - int(r["transp"])) * 1000))
                blip_els[0].append(amf)
        if r.get("wrap"):
            side = r["wrap"]
            behind = side == "behind"
            overlay = side in ("behind", "front")
            anchor = OxmlElement("wp:anchor")
            for key, val in {
                "distT": 0,
                "distB": 0,
                "distL": 0 if overlay else 91440,
                "distR": 0 if overlay else 91440,
                "simplePos": 0,
                "relativeHeight": 251658240,
                "behindDoc": 1 if behind else 0,
                "locked": 0,
                "layoutInCell": 1,
                "allowOverlap": 1 if overlay else 0,
            }.items():
                anchor.set(key, str(val))
            simple = OxmlElement("wp:simplePos")
            simple.set("x", "0")
            simple.set("y", "0")
            anchor.append(simple)
            px_val = int(r.get("px", "0"))
            py_val = int(r.get("py", "0"))
            page_anchor = r.get("imgAnchor") == "page"
            pos_h = OxmlElement("wp:positionH")
            pos_h.set("relativeFrom", "page" if page_anchor else "column")
            if px_val:
                h_val = OxmlElement("wp:posOffset")
                h_val.text = str(px_val * 9525)
            else:
                h_val = OxmlElement("wp:align")
                h_val.text = r.get("imgAlign") or (
                    "center" if side == "block" else ("left" if overlay else side)
                )
            pos_h.append(h_val)
            anchor.append(pos_h)
            pos_v = OxmlElement("wp:positionV")
            pos_v.set("relativeFrom", "page" if page_anchor else "paragraph")
            v_val = OxmlElement("wp:posOffset")
            v_val.text = str(py_val * 9525)
            pos_v.append(v_val)
            anchor.append(pos_v)
            anchor.append(inline.extent)
            if overlay:
                wrap = OxmlElement("wp:wrapNone")
            elif side == "block":
                wrap = OxmlElement("wp:wrapTopAndBottom")
            else:
                wrap = OxmlElement("wp:wrapSquare")
                wrap.set("wrapText", "bothSides")
            anchor.append(wrap)
            anchor.extend(list(inline))
            inline.getparent().replace(inline, anchor)
        return
    run.text = r["t"]
    for k in ("bold", "italic", "underline", "strike"):
        if k in r:
            setattr(run.font, k, r[k] == "1")
    if "font" in r:
        run.font.name = r["font"]
        run._r.rPr.rFonts.set(qn("w:eastAsia"), r["font"])
    if "size" in r:
        run.font.size = Pt(float(r["size"]))
    if "script" in r:
        if r["script"] == "sup":
            run.font.superscript = True
        else:
            run.font.subscript = True
    if "color" in r:
        run.font.color.rgb = RGBColor.from_string(r["color"][1:])
    if "fill" in r:
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), r["fill"][1:])
        run._r.get_or_add_rPr().append(shd)


def _numbering(doc, style, start=1):
    root = doc.part.numbering_part.element
    aid = (
        max(
            int(n.get(qn("w:abstractNumId"))) for n in root.findall(qn("w:abstractNum"))
        )
        + 1
    )
    definition = OxmlElement("w:abstractNum")
    definition.set(qn("w:abstractNumId"), str(aid))
    level = etree.SubElement(definition, qn("w:lvl"))
    level.set(qn("w:ilvl"), "0")
    for tag, val in (
        ("start", str(max(1, min(9999, start)))),
        ("numFmt", NUM_FORMAT.get(style, "bullet")),
        ("lvlText", BULLETS.get(style, "%1、" if style == "cjk" else "%1.")),
    ):
        etree.SubElement(level, qn("w:" + tag)).set(qn("w:val"), val)
    indent = etree.SubElement(etree.SubElement(level, qn("w:pPr")), qn("w:ind"))
    indent.set(qn("w:left"), "420")
    indent.set(qn("w:hanging"), "360")
    root.insert(root.index(root.find(qn("w:num"))), definition)
    num_el = root.add_num(aid)
    if start != 1:
        ov = OxmlElement("w:lvlOverride")
        ov.set(qn("w:ilvl"), "0")
        so = OxmlElement("w:startOverride")
        so.set(qn("w:val"), str(max(1, min(9999, start))))
        ov.append(so)
        num_el.append(ov)
    return num_el.numId


def _watermark(section, text):
    pict = OxmlElement("w:pict")
    section.header.paragraphs[0].add_run()._r.append(pict)
    shape = etree.SubElement(pict, VML + "shape", nsmap={"v": VML[1:-1]})
    shape.set("id", "PowerPlusWaterMarkObject1")
    shape.set("type", "#_x0000_t136")
    shape.set(
        "style",
        "position:absolute;width:360pt;height:80pt;rotation:330;z-index:-251654144;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin",
    )
    shape.set("fillcolor", "#c8d1dc")
    shape.set("stroked", "f")
    etree.SubElement(
        shape,
        VML + "textpath",
        on="t",
        string=text,
        style='font-family:"等线";font-size:1pt',
    )


def _write(p, block, num_id=None, block_revs=None, rev_counter=None, paper=None, cite_ctx=None):
    style = block.get("style", "")
    if style.startswith("h"):
        p.style = "Heading " + style[1:]
    elif style == "compact":
        p.style = "No Spacing"
    elif style == "quote":
        p.style = "Quote"
    elif style.startswith("cs_"):
        p._p.get_or_add_pPr().get_or_add_pStyle().val = style
    if num_id is not None:
        numbering = p._p.get_or_add_pPr().get_or_add_numPr()
        numbering.get_or_add_ilvl().val = 0
        numbering.get_or_add_numId().val = num_id
    elif block.get("list"):
        p.style = "List Bullet" if block["list"] == "bullet" else "List Number"
    if "align" in block:
        p.alignment = ALIGN[block["align"]]
    pf = p.paragraph_format
    for key, attr in FLOW.items():
        if key in block:
            setattr(pf, attr, block[key] == "1")
    if block.get("break"):
        pf.page_break_before = True
    if block.get("colBreak"):
        r_br = OxmlElement("w:r")
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "column")
        r_br.append(br)
        p._p.append(r_br)
    if "line" in block:
        rule = block.get("lineRule", "auto")
        if rule == "atLeast":
            pf.line_spacing_rule = LineRule.AT_LEAST
            pf.line_spacing = Pt(float(block["line"]))
        elif rule == "exact":
            pf.line_spacing_rule = LineRule.EXACTLY
            pf.line_spacing = Pt(float(block["line"]))
        else:
            pf.line_spacing = float(block["line"])
    if "contextual" in block:
        ctx = OxmlElement("w:contextualSpacing")
        if block["contextual"] == "0":
            ctx.set(qn("w:val"), "0")
        p._p.get_or_add_pPr().append(ctx)
    if block.get("tabs"):
        tabs_el = OxmlElement("w:tabs")
        for stop in block["tabs"].split(";"):
            pos_px, t_align, t_leader = stop.split(":")
            tab_el = OxmlElement("w:tab")
            tab_el.set(qn("w:val"), t_align)
            if t_leader != "none":
                tab_el.set(qn("w:leader"), t_leader)
            tab_el.set(qn("w:pos"), str(int(pos_px) * 15))
            tabs_el.append(tab_el)
        p._p.get_or_add_pPr().append(tabs_el)
    for k, key in SPACING.items():
        if k in block:
            setattr(pf, key, Pt(int(block[k]) * 0.75))
    if "shading" in block:
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), block["shading"][1:])
        p._p.get_or_add_pPr().append(shd)
    if "border" in block:
        pbdr = OxmlElement("w:pBdr")
        kind = block["border"]
        sides = ("top", "left", "bottom", "right") if kind == "box" else (kind,)
        for side in sides:
            el = OxmlElement("w:" + side)
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "18" if kind == "left" else "6")
            el.set(qn("w:space"), "8" if kind == "left" else "4")
            el.set(qn("w:color"), "446995" if kind == "left" else "888888")
            pbdr.append(el)
        p._p.get_or_add_pPr().append(pbdr)
    # Emit native revisions only where offsets map directly onto ordinary text.
    if (
        not block_revs
        or len(block_revs) != 1
        or any(
            {"paper", "img", "math", "cite", "link"} & r.keys() for r in block["runs"]
        )
    ):
        paper.runs(p, block, lambda para, run: _run(para, run, cite_ctx))
        return
    from datetime import UTC, datetime

    text_full = "".join(r["t"] for r in block["runs"])
    rev = block_revs[0]
    local_start = max(0, min(len(text_full), rev["local_start"]))
    removed = rev["removed"]
    inserted = rev["inserted"]
    local_end = min(len(text_full), local_start + len(removed))
    author = rev.get("author", "审阅者")[:80]
    stamp = rev.get("stamp", 0)
    iso_date = (
        datetime.fromtimestamp(stamp, tz=UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
        if stamp
        else "2026-01-01T00:00:00Z"
    )
    prefix = text_full[:local_start]
    mid = text_full[local_start:local_end]
    suffix = text_full[local_end:]
    if prefix:
        p.add_run(prefix)
    if mid:
        rev_counter[0] += 1
        del_el = OxmlElement("w:del")
        del_el.set(qn("w:id"), str(rev_counter[0]))
        del_el.set(qn("w:author"), author)
        del_el.set(qn("w:date"), iso_date)
        r_el = OxmlElement("w:r")
        dt = OxmlElement("w:delText")
        dt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        dt.text = mid
        r_el.append(dt)
        del_el.append(r_el)
        p._p.append(del_el)
    if inserted:
        rev_counter[0] += 1
        ins_el = OxmlElement("w:ins")
        ins_el.set(qn("w:id"), str(rev_counter[0]))
        ins_el.set(qn("w:author"), author)
        ins_el.set(qn("w:date"), iso_date)
        r_el = OxmlElement("w:r")
        t_el = OxmlElement("w:t")
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_el.text = inserted
        r_el.append(t_el)
        ins_el.append(r_el)
        p._p.append(ins_el)
    if suffix:
        p.add_run(suffix)


def _child_text_len(el):
    if el.tag == qn("w:r"):
        if el.find(qn("w:drawing")) is not None:
            return 1
        if (
            el.find(qn("w:footnoteReference")) is not None
            or el.find(qn("w:endnoteReference")) is not None
        ):
            return 1
        return sum(
            len(c.text or "") if c.tag in (qn("w:t"), qn("w:delText")) else 1
            for c in el
            if c.tag
            in (qn("w:t"), qn("w:delText"), qn("w:tab"), qn("w:br"), qn("w:cr"))
        )
    if el.tag == qn("w:hyperlink"):
        return sum(_child_text_len(c) for c in el)
    if el.tag in (qn("m:oMath"), qn("m:oMathPara")):
        return 1
    return 0


def _split_plain_run(r_el, offset):
    t_els = [c for c in r_el if c.tag == qn("w:t")]
    if len(t_els) != 1 or any(
        c.tag not in (qn("w:rPr"), qn("w:t")) for c in r_el
    ):
        return None
    txt = t_els[0].text or ""
    if not (0 < offset < len(txt)):
        return None
    left_txt, right_txt = txt[:offset], txt[offset:]
    t_els[0].text = left_txt
    t_els[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r_right = OxmlElement("w:r")
    rpr = r_el.find(qn("w:rPr"))
    if rpr is not None:
        r_right.append(etree.fromstring(etree.tostring(rpr)))
    t_right = OxmlElement("w:t")
    t_right.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_right.text = right_txt
    r_right.append(t_right)
    r_el.addnext(r_right)
    return r_right


def _inject_comment_markers(p_el, markers):
    """Insert (local_offset, order, elem) markers into paragraph XML preserving run formatting."""
    for target_off, _, elem in sorted(markers, key=lambda x: (x[0], x[1])):
        cur = 0
        placed = False
        for child in list(p_el):
            if child.tag in (
                qn("w:pPr"),
                qn("w:bookmarkStart"),
                qn("w:bookmarkEnd"),
                qn("w:commentRangeStart"),
                qn("w:commentRangeEnd"),
            ):
                continue
            clen = _child_text_len(child)
            if clen == 0:
                continue
            if target_off <= cur:
                child.addprevious(elem)
                placed = True
                break
            if cur < target_off < cur + clen:
                if child.tag == qn("w:r"):
                    right_el = _split_plain_run(child, target_off - cur)
                    if right_el is not None:
                        right_el.addprevious(elem)
                        placed = True
                        break
                child.addnext(elem)
                placed = True
                break
            cur += clen
            if target_off == cur:
                child.addnext(elem)
                placed = True
                break
        if not placed:
            p_el.append(elem)


def _write_comments_parts(doc, emitted_paras, spans, comments):
    from datetime import UTC, datetime

    W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
    W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
    W14_PARA_ID = f"{{{W14_NS}}}paraId"
    W15_PARA_ID = f"{{{W15_NS}}}paraId"
    W15_DONE = f"{{{W15_NS}}}done"
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    comments_root = etree.Element(
        qn("w:comments"), nsmap={"w": W_NS, "w14": W14_NS}
    )
    ext_root = etree.Element(
        f"{{{W15_NS}}}commentsEx", nsmap={"w15": W15_NS}
    )
    block_markers: dict[int, list] = {}
    total_len = spans[-1][2] if spans else 0

    def locate(offset):
        for idx, b_start, b_end in spans:
            if b_start <= offset <= b_end:
                return idx, offset - b_start
        return (len(spans) - 1, spans[-1][2] - spans[-1][1]) if spans else (0, 0)

    cid = 0
    for thread in comments:
        text = (thread.get("text") or "").strip()
        if not text:
            continue
        author = (thread.get("name") or thread.get("author") or "协作者")[:80]
        if author.startswith("外部批注 · "):
            author = author[len("外部批注 · ") :] or "外部作者"
        stamp = thread.get("stamp", 0)
        iso_date = (
            datetime.fromtimestamp(stamp, tz=UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
            if isinstance(stamp, (int, float)) and stamp > 0
            else (thread.get("date") or "2026-01-01T00:00:00Z")
        )
        c_el = etree.SubElement(comments_root, qn("w:comment"))
        c_el.set(qn("w:id"), str(cid))
        c_el.set(qn("w:author"), author)
        c_el.set(qn("w:date"), iso_date)
        c_el.set(qn("w:initials"), author[:2])

        para_id = f"{0x10000000 + cid:08X}"
        lines = [line for line in text.split("\n") if line] or [text]
        for rep in thread.get("replies") or []:
            r_txt = (rep.get("text") or "").strip()
            r_name = (rep.get("name") or "协作者")[:80]
            if r_txt:
                lines.append(f"[回复 · {r_name}] {r_txt}")
        last_p = None
        for line in lines:
            p_el = etree.SubElement(c_el, qn("w:p"))
            r_el = etree.SubElement(p_el, qn("w:r"))
            t_el = etree.SubElement(r_el, qn("w:t"))
            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t_el.text = line
            last_p = p_el
        if last_p is not None:
            last_p.set(W14_PARA_ID, para_id)
        ex_el = etree.SubElement(ext_root, f"{{{W15_NS}}}commentEx")
        ex_el.set(W15_PARA_ID, para_id)
        ex_el.set(W15_DONE, "1" if thread.get("resolved") else "0")

        anchor = thread.get("anchor")
        if (
            anchor
            and not anchor.get("lost")
            and 0 <= anchor.get("start", 0) < anchor.get("end", 0) <= total_len
        ):
            s_idx, s_off = locate(anchor["start"])
            e_idx, e_off = locate(anchor["end"])
            rs = OxmlElement("w:commentRangeStart")
            rs.set(qn("w:id"), str(cid))
            re_el = OxmlElement("w:commentRangeEnd")
            re_el.set(qn("w:id"), str(cid))
            ref_r = OxmlElement("w:r")
            ref_el = OxmlElement("w:commentReference")
            ref_el.set(qn("w:id"), str(cid))
            ref_r.append(ref_el)
            block_markers.setdefault(s_idx, []).append((s_off, 0, rs))
            block_markers.setdefault(e_idx, []).append((e_off, 1, re_el))
            block_markers.setdefault(e_idx, []).append((e_off, 2, ref_r))
        elif emitted_paras:
            ref_r = OxmlElement("w:r")
            ref_el = OxmlElement("w:commentReference")
            ref_el.set(qn("w:id"), str(cid))
            ref_r.append(ref_el)
            emitted_paras[0]._p.append(ref_r)
        cid += 1

    if cid == 0:
        return
    for b_idx, markers in block_markers.items():
        if b_idx in emitted_paras:
            _inject_comment_markers(emitted_paras[b_idx]._p, markers)
    package = doc.part.package
    cpart = Part(
        PackURI("/word/comments.xml"),
        CT.WML_COMMENTS,
        etree.tostring(comments_root, encoding="UTF-8", xml_declaration=True),
        package,
    )
    doc.part.relate_to(cpart, RT.COMMENTS)
    ext_part = Part(
        PackURI("/word/commentsExtended.xml"),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
        etree.tostring(ext_root, encoding="UTF-8", xml_declaration=True),
        package,
    )
    doc.part.relate_to(
        ext_part,
        "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
    )


def write_docx(model, revisions=None, comments=None):
    validate(model)
    doc = Document()
    section = doc.sections[0]
    page = model["page"]
    if page["w"] > page["h"]:
        section.orientation = WD_ORIENT.LANDSCAPE
    for k, key in MARGINS.items():
        setattr(section, key, Pt(page[k] * 0.75))
    if page.get("cols") in ("2", "3", "left", "right"):
        cols_el = section._sectPr.find(qn("w:cols"))
        if cols_el is None:
            cols_el = OxmlElement("w:cols")
            section._sectPr.append(cols_el)
        gap_dxa = int(page.get("colGap") or 28) * 15
        cols_el.set(qn("w:space"), str(gap_dxa))
        if page.get("colRule") == "1":
            cols_el.set(qn("w:sep"), "1")
        if page["cols"] in ("left", "right"):
            cols_el.set(qn("w:num"), "2")
            cols_el.set(qn("w:equalWidth"), "0")
            usable = max(3600, round((page["w"] - page["left"] - page["right"]) * 15) - gap_dxa)
            narrow = usable // 3
            wide = usable - narrow
            for w_val in (narrow, wide) if page["cols"] == "left" else (wide, narrow):
                c_el = OxmlElement("w:col")
                c_el.set(qn("w:w"), str(w_val))
                c_el.set(qn("w:space"), str(gap_dxa))
                cols_el.append(c_el)
        else:
            cols_el.set(qn("w:num"), page["cols"])
    if page.get("tabStop"):
        dts = doc.settings.element.find(qn("w:defaultTabStop"))
        if dts is None:
            dts = OxmlElement("w:defaultTabStop")
            doc.settings.element.append(dts)
        dts.set(qn("w:val"), str(int(page["tabStop"]) * 15))
    for tag, fmt_key, start_key in (
        ("footnotePr", "fnFmt", "fnStart"),
        ("endnotePr", "enFmt", "enStart"),
    ):
        if page.get(fmt_key) or page.get(start_key):
            npr = OxmlElement("w:" + tag)
            if page.get(fmt_key):
                nf = OxmlElement("w:numFmt")
                nf.set(qn("w:val"), page[fmt_key])
                npr.append(nf)
            if page.get(start_key):
                ns = OxmlElement("w:numStart")
                ns.set(qn("w:val"), page[start_key])
                npr.append(ns)
            doc.settings.element.append(npr)
    if page.get("headingNum") or page.get("citeStyle"):
        dvars = OxmlElement("w:docVars")
        if page.get("headingNum"):
            dv = OxmlElement("w:docVar")
            dv.set(qn("w:name"), "coHeadingNum")
            dv.set(qn("w:val"), page["headingNum"])
            dvars.append(dv)
        if page.get("citeStyle"):
            dv = OxmlElement("w:docVar")
            dv.set(qn("w:name"), "coCiteStyle")
            dv.set(qn("w:val"), page["citeStyle"])
            dvars.append(dv)
        doc.settings.element.append(dvars)
    if page.get("customStyles"):
        for cs in json.loads(page["customStyles"]):
            st_el = OxmlElement("w:style")
            st_el.set(qn("w:type"), "paragraph")
            st_el.set(qn("w:styleId"), cs["id"])
            st_el.set(qn("w:customStyle"), "1")
            nm = OxmlElement("w:name")
            nm.set(qn("w:val"), cs["name"])
            st_el.append(nm)
            based = OxmlElement("w:basedOn")
            based.set(qn("w:val"), "Normal")
            st_el.append(based)
            ppr = OxmlElement("w:pPr")
            if cs.get("align"):
                jc = OxmlElement("w:jc")
                jc.set(qn("w:val"), cs["align"])
                ppr.append(jc)
            if cs.get("before") or cs.get("after") or cs.get("line"):
                sp = OxmlElement("w:spacing")
                if cs.get("before"):
                    sp.set(qn("w:before"), str(int(cs["before"]) * 20))
                if cs.get("after"):
                    sp.set(qn("w:after"), str(int(cs["after"]) * 20))
                if cs.get("line"):
                    sp.set(qn("w:line"), str(round(float(cs["line"]) * 240)))
                    sp.set(qn("w:lineRule"), "auto")
                ppr.append(sp)
            if cs.get("indent"):
                ind = OxmlElement("w:ind")
                ind.set(qn("w:left"), str(int(cs["indent"]) * 20))
                ppr.append(ind)
            if len(ppr):
                st_el.append(ppr)
            rpr = OxmlElement("w:rPr")
            if cs.get("font"):
                rf = OxmlElement("w:rFonts")
                rf.set(qn("w:ascii"), cs["font"])
                rf.set(qn("w:hAnsi"), cs["font"])
                rf.set(qn("w:eastAsia"), cs["font"])
                rpr.append(rf)
            if cs.get("bold") == "1":
                rpr.append(OxmlElement("w:b"))
            if cs.get("italic") == "1":
                rpr.append(OxmlElement("w:i"))
            if cs.get("color"):
                cl = OxmlElement("w:color")
                cl.set(qn("w:val"), cs["color"][1:].upper())
                rpr.append(cl)
            if cs.get("size"):
                sz = OxmlElement("w:sz")
                sz.set(qn("w:val"), str(round(float(cs["size"]) * 2)))
                rpr.append(sz)
            if len(rpr):
                st_el.append(rpr)
            doc.styles.element.append(st_el)
    if page.get("bg"):
        background = OxmlElement("w:background")
        background.set(qn("w:color"), page["bg"][1:])
        doc._element.insert(0, background)
        doc.settings.element.insert(0, OxmlElement("w:displayBackgroundShape"))
    if page.get("header"):
        section.header.is_linked_to_previous = False
        section.header.paragraphs[0].text = page["header"]
    if page.get("watermark"):
        _watermark(section, page["watermark"])
    if page.get("footer"):
        section.footer.paragraphs[0].text = page["footer"]
    if page.get("diffFirst") == "1":
        section.different_first_page_header_footer = True
        if page.get("headerFirst"):
            section.first_page_header.is_linked_to_previous = False
            section.first_page_header.paragraphs[0].text = page["headerFirst"]
        if page.get("footerFirst"):
            section.first_page_footer.is_linked_to_previous = False
            section.first_page_footer.paragraphs[0].text = page["footerFirst"]
    if page.get("diffOddEven") == "1":
        doc.settings.odd_and_even_pages_header_footer = True
        if page.get("headerEven"):
            section.even_page_header.is_linked_to_previous = False
            section.even_page_header.paragraphs[0].text = page["headerEven"]
        if page.get("footerEven"):
            section.even_page_footer.is_linked_to_previous = False
            section.even_page_footer.paragraphs[0].text = page["footerEven"]
    if page.get("pageFormat") or page.get("pageStart"):
        pgnum = OxmlElement("w:pgNumType")
        if page.get("pageFormat"):
            pgnum.set(qn("w:fmt"), page["pageFormat"])
        if page.get("pageStart"):
            pgnum.set(qn("w:start"), page["pageStart"])
        section._sectPr.insert_element_before(
            pgnum, "w:cols", "w:docGrid", "w:sectPrChange"
        )
    if page.get("pageNum"):
        edge, side = page["pageNum"].split("-")
        story = section.header if edge == "top" else section.footer
        fp = story.paragraphs[0]
        if fp.text:
            fp = story.add_paragraph()
        fp.alignment = {
            "left": Align.LEFT,
            "right": Align.RIGHT,
            "center": Align.CENTER,
        }[side]
        for code in ["PAGE", "NUMPAGES"] if page.get("pageTotal") else ["PAGE"]:
            if code == "NUMPAGES":
                fp.add_run(" / ")
            fld = OxmlElement("w:fldSimple")
            fld.set(qn("w:instr"), code)
            fp._p.append(fld)
    normal = doc.styles["Normal"]
    normal.font.name = "等线"
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "等线")
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(0)
    for i, size in enumerate((22, 18, 16, 14, 12, 11), 1):
        style = doc.styles[f"Heading {i}"]
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string("000000")
        style.paragraph_format.space_before = Pt(9)
        style.paragraph_format.space_after = Pt(6)
    paper = PaperWriter(doc, model, ALIGN)
    spans = []
    cursor = 0
    for idx, blk in enumerate(model["blocks"]):
        txt = "".join(r["t"] for r in blk["runs"])
        spans.append((idx, cursor, cursor + len(txt)))
        cursor += len(txt) + 1
    block_rev_map: dict[int, list] = {}
    if revisions:
        # Map flat text offsets of pending suggestions onto individual blocks.
        for rv in revisions:
            ch = rv.get("change")
            if not ch:
                continue
            st = ch.get("start", 0)
            rem = ch.get("removed", "")
            ins = ch.get("inserted", "")
            if "\n" in rem or "\n" in ins or (not rem and not ins):
                continue
            for idx, b_start, b_end in spans:
                if b_start <= st and st + len(rem) <= b_end:
                    block_rev_map.setdefault(idx, []).append(
                        {
                            "local_start": st - b_start,
                            "removed": rem,
                            "inserted": ins,
                            "author": rv.get("name")
                            or rv.get("authorName")
                            or "审阅者",
                            "stamp": rv.get("stamp", 0),
                        }
                    )
                    break
    rev_counter = [0]
    emitted_paras = {}
    table = None
    tr_el = None
    col_dxa = 2400
    variant = num_id = None
    extra_sections = []
    if page.get("sections"):
        try:
            extra_sections = json.loads(page["sections"])
        except ValueError:
            extra_sections = []
    sec_write_idx = 0

    def _configure_extra_section(sec, scfg):
        sw = scfg.get("w") or page["w"]
        sh = scfg.get("h") or page["h"]
        sec.orientation = WD_ORIENT.LANDSCAPE if sw > sh else WD_ORIENT.PORTRAIT
        sec.page_width = Pt(sw * 0.75)
        sec.page_height = Pt(sh * 0.75)
        for mk, mkey in (("left", "left_margin"), ("right", "right_margin"), ("top", "top_margin"), ("bottom", "bottom_margin")):
            setattr(sec, mkey, Pt(page[mk] * 0.75))
        s_cols_val = scfg.get("cols") or ""
        if s_cols_val in ("1", "2", "3", "left", "right"):
            c_el = sec._sectPr.find(qn("w:cols"))
            if c_el is None:
                c_el = OxmlElement("w:cols")
                sec._sectPr.append(c_el)
            for child in list(c_el):
                c_el.remove(child)
            c_el.attrib.clear()
            gap_dxa = int(scfg.get("colGap") or page.get("colGap") or 28) * 15
            c_el.set(qn("w:space"), str(gap_dxa))
            if scfg.get("colRule") == "1":
                c_el.set(qn("w:sep"), "1")
            if s_cols_val in ("left", "right"):
                c_el.set(qn("w:num"), "2")
                c_el.set(qn("w:equalWidth"), "0")
                usable = max(3600, round((sw - page["left"] - page["right"]) * 15) - gap_dxa)
                narrow = usable // 3
                wide = usable - narrow
                for w_val in (narrow, wide) if s_cols_val == "left" else (wide, narrow):
                    col_child = OxmlElement("w:col")
                    col_child.set(qn("w:w"), str(w_val))
                    col_child.set(qn("w:space"), str(gap_dxa))
                    c_el.append(col_child)
            else:
                c_el.set(qn("w:num"), s_cols_val)
        unlinked = scfg.get("linkHeader") == "0"
        sec.header.is_linked_to_previous = not unlinked
        sec.footer.is_linked_to_previous = not unlinked
        if unlinked:
            if scfg.get("header"):
                sec.header.paragraphs[0].text = scfg["header"]
            if scfg.get("footer"):
                sec.footer.paragraphs[0].text = scfg["footer"]
            eff_pn = scfg.get("pageNum") or page.get("pageNum") or ""
            if eff_pn:
                edge, side = eff_pn.split("-")
                story = sec.header if edge == "top" else sec.footer
                fp = story.paragraphs[0]
                if fp.text:
                    fp = story.add_paragraph()
                fp.alignment = {
                    "left": Align.LEFT,
                    "right": Align.RIGHT,
                    "center": Align.CENTER,
                }[side]
                for code in ["PAGE", "NUMPAGES"] if page.get("pageTotal") else ["PAGE"]:
                    if code == "NUMPAGES":
                        fp.add_run(" / ")
                    fld = OxmlElement("w:fldSimple")
                    fld.set(qn("w:instr"), code)
                    fp._p.append(fld)
        for old_pg in list(sec._sectPr.findall(qn("w:pgNumType"))):
            sec._sectPr.remove(old_pg)
        if scfg.get("pageFormat") or scfg.get("pageStart"):
            pgnum = OxmlElement("w:pgNumType")
            if scfg.get("pageFormat"):
                pgnum.set(qn("w:fmt"), scfg["pageFormat"])
            if scfg.get("pageStart"):
                pgnum.set(qn("w:start"), scfg["pageStart"])
            sec._sectPr.insert_element_before(
                pgnum, "w:cols", "w:docGrid", "w:sectPrChange"
            )

    cite_ctx = {"style": page.get("citeStyle") or "author-year", "order": {}}
    for index, block in enumerate(model["blocks"]):
        if index > 0 and block.get("secBreak") in ("nextPage", "continuous"):
            table = None
            tr_el = None
            start_kind = (
                WD_SECTION.CONTINUOUS
                if block["secBreak"] == "continuous"
                else WD_SECTION.NEW_PAGE
            )
            new_sec = doc.add_section(start_kind)
            carrier = doc.element.body.findall(qn("w:p"))[-1]
            prev_sib = carrier.getprevious()
            if (
                prev_sib is not None
                and prev_sib.tag == qn("w:p")
                and prev_sib.find(qn("w:pPr") + "/" + qn("w:sectPr")) is None
            ):
                sp = carrier.find(qn("w:pPr") + "/" + qn("w:sectPr"))
                if sp is not None:
                    prev_ppr = prev_sib.find(qn("w:pPr"))
                    if prev_ppr is None:
                        prev_ppr = OxmlElement("w:pPr")
                        prev_sib.insert(0, prev_ppr)
                    prev_ppr.append(sp)
                    doc.element.body.remove(carrier)
            scfg = (
                extra_sections[sec_write_idx]
                if sec_write_idx < len(extra_sections)
                else {}
            )
            sec_write_idx += 1
            _configure_extra_section(new_sec, scfg)
        if "cell" in block:
            col, total = map(int, block["cell"].split("/"))
            if col == 1:
                width = sum(
                    int(b.get("span", 1))
                    for b in model["blocks"][index : index + total]
                )
                if table is None or len(table.columns) != width:
                    table = doc.add_table(rows=0, cols=width)
                    table.style = "Table Grid"
                    usable_dxa = max(
                        2400, round((page["w"] - page["left"] - page["right"]) * 15)
                    )
                    col_dxa = max(600, usable_dxa // width)
                    t_fit = block.get("tblFit")
                    if t_fit in ("window", "content", "fixed"):
                        tbl_pr = table._tbl.tblPr
                        for old_el in list(tbl_pr.findall(qn("w:tblW"))) + list(
                            tbl_pr.findall(qn("w:tblLayout"))
                        ):
                            tbl_pr.remove(old_el)
                        tw = OxmlElement("w:tblW")
                        if t_fit == "window":
                            tw.set(qn("w:w"), "5000")
                            tw.set(qn("w:type"), "pct")
                        elif t_fit == "content":
                            tw.set(qn("w:w"), "0")
                            tw.set(qn("w:type"), "auto")
                        else:
                            row_sum = sum(
                                int(b.get("colW") or 0) * 15
                                or col_dxa * int(b.get("span", 1))
                                for b in model["blocks"][index : index + total]
                            )
                            tw.set(qn("w:w"), str(row_sum))
                            tw.set(qn("w:type"), "dxa")
                        tbl_pr.append(tw)
                        tl = OxmlElement("w:tblLayout")
                        tl.set(qn("w:type"), "fixed" if t_fit == "fixed" else "autofit")
                        tbl_pr.append(tl)
                tr_el = OxmlElement("w:tr")
                if block.get("rowH") or block.get("tblHeader") == "1":
                    tr_pr = OxmlElement("w:trPr")
                    if block.get("rowH"):
                        tr_h = OxmlElement("w:trHeight")
                        tr_h.set(qn("w:val"), str(int(block["rowH"]) * 15))
                        tr_h.set(qn("w:hRule"), "atLeast")
                        tr_pr.append(tr_h)
                    if block.get("tblHeader") == "1":
                        tr_pr.append(OxmlElement("w:tblHeader"))
                    tr_el.append(tr_pr)
                table._tbl.append(tr_el)
            span = int(block.get("span", 1))
            tc = OxmlElement("w:tc")
            tc_pr = OxmlElement("w:tcPr")
            tc_w = OxmlElement("w:tcW")
            tc_w.set(
                qn("w:w"),
                str(int(block["colW"]) * 15)
                if block.get("colW")
                else str(col_dxa * span),
            )
            tc_w.set(qn("w:type"), "dxa")
            tc_pr.append(tc_w)
            if span > 1:
                gs = OxmlElement("w:gridSpan")
                gs.set(qn("w:val"), str(span))
                tc_pr.append(gs)
            if block.get("vmerge"):
                vm = OxmlElement("w:vMerge")
                if block["vmerge"] == "restart":
                    vm.set(qn("w:val"), "restart")
                tc_pr.append(vm)
            tc.append(tc_pr)
            p_el = OxmlElement("w:p")
            tc.append(p_el)
            tr_el.append(tc)
            p = Paragraph(p_el, table)
        else:
            table = None
            tr_el = None
            p = doc.add_paragraph()
        next_style = block.get("listStyle") if block.get("list") else None
        list_start = int(block["listStart"]) if block.get("listStart") else None
        if list_start is not None and block.get("list") == "number":
            variant = next_style or "decimal"
            num_id = _numbering(doc, variant, list_start)
        elif not block.get("list"):
            variant = None
            num_id = None
        elif next_style != variant and not (
            block.get("list") == "number"
            and not next_style
            and variant == "decimal"
            and num_id is not None
        ):
            variant = next_style
            num_id = _numbering(doc, variant) if variant else None
        mark = paper.start(p, "Ch" + block["anchor"]) if block.get("anchor") else None
        _write(p, block, num_id, block_rev_map.get(index), rev_counter, paper, cite_ctx)
        if mark:
            paper.end(p, mark)
        emitted_paras[index] = p
    if comments:
        _write_comments_parts(doc, emitted_paras, spans, comments)
    paper.finish()
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()
