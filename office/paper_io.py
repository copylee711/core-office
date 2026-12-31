"""WordprocessingML for heading definitions, footnotes, bookmarks and fields."""

import json
import re

from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from lxml import etree

from .word import RUN, validate_paper


def add(parent, tag, **attrs):
    item = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        item.set(qn("w:" + k), str(v))
    parent.append(item)
    return item


def field(p, code, result, locked=False):
    attrs = {"fldCharType": "begin", "dirty": "true"}
    if locked:
        attrs["fldLock"] = "true"
    add(p.add_run()._r, "fldChar", **attrs)
    instr = add(p.add_run()._r, "instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " " + code + " "
    add(p.add_run()._r, "fldChar", fldCharType="separate")
    p.add_run(result)
    add(p.add_run()._r, "fldChar", fldCharType="end")


def roman_lower(n: int) -> str:
    parts = []
    for val, sym in (
        (1000, "m"),
        (900, "cm"),
        (500, "d"),
        (400, "cd"),
        (100, "c"),
        (90, "xc"),
        (50, "l"),
        (40, "xl"),
        (10, "x"),
        (9, "ix"),
        (5, "v"),
        (4, "iv"),
        (1, "i"),
    ):
        while n >= val:
            parts.append(sym)
            n -= val
    return "".join(parts) or str(n)


class PaperWriter:
    def __init__(self, doc, model, align):
        self.doc = doc
        self.marks = 0
        self.notes = OxmlElement("w:footnotes")
        for n, kind in [(-1, "separator"), (0, "continuationSeparator")]:
            node = add(self.notes, "footnote", id=n, type=kind)
            add(add(add(node, "p"), "r"), kind)
        self.endnotes = OxmlElement("w:endnotes")
        for n, kind in [(-1, "separator"), (0, "continuationSeparator")]:
            node = add(self.endnotes, "endnote", id=n, type=kind)
            add(add(add(node, "p"), "r"), kind)
        self.targets = {}
        self.numbers = {}
        self.captions = {}
        self.caption_entries = {"图": [], "表": [], "公式": []}
        self.bookmark_names = {}
        self.headings = []
        self.counts = {}
        levels = {}
        for n in range(1, 7):
            key = f"h{n}"
            levels[key] = n
            if key not in model["page"]:
                continue
            f, size, color, bold, a, before, after, level, indent, italic, spacing = (
                json.loads(model["page"][key])
            )
            levels[key] = int(level)
            style = doc.styles[f"Heading {n}"]
            style.font.name = f
            fonts = style.element.rPr.rFonts
            for attr in list(fonts.attrib):
                if "theme" in attr.lower():
                    del fonts.attrib[attr]
            fonts.set(qn("w:eastAsia"), f)
            style.font.size = Pt(int(size))
            style.font.color.rgb = RGBColor.from_string(color[1:])
            style.font.bold = bold == "1"
            fmt = style.paragraph_format
            style.font.italic = italic == "1"
            fmt.line_spacing = float(spacing)
            fmt.alignment = align[a]
            fmt.left_indent = Pt(int(indent))
            fmt.space_before = Pt(int(before))
            fmt.space_after = Pt(int(after))
            style.element.xpath("./w:pPr/w:outlineLvl")[0].set(
                qn("w:val"), str(int(level) - 1 if level != "0" else 9)
            )
        counts = {}
        for b in model["blocks"]:
            text = "".join(r["t"] for r in b["runs"] if "paper" not in r)
            level = levels.get(b.get("style"), 0)
            if level:
                self.headings.append((level, text))
            if b.get("anchor"):
                self.targets[b["anchor"]] = ("Ch", text)
                match = re.match(
                    r"^(?:第[一二三四五六七八九十百\d]+[章节]|\d+(?:\.\d+)*|\[\d+\])",
                    text,
                )
                if (
                    match
                    and not b.get("list")
                    and all(set(r) == {"t"} for r in b["runs"])
                ):
                    self.numbers[b["anchor"]] = match[0]
            for r in b["runs"]:
                if "paper" not in r:
                    continue
                kind, key, val, *_ = json.loads(r["paper"])
                if kind in ("note", "endnote", "caption"):
                    label = kind if kind in ("note", "endnote") else val
                    counts[label] = counts.get(label, 0) + 1
                    num = (
                        roman_lower(counts[label])
                        if kind == "endnote"
                        else str(counts[label])
                    )
                    if kind == "caption":
                        self.captions[key] = text
                        cap_num = f"({num})" if val == "公式" else val + " " + num
                        entry_line = (
                            f"{cap_num} {text.strip()}".strip()
                            if text.strip()
                            else cap_num
                        )
                        self.caption_entries.setdefault(val, []).append(entry_line)
                    self.targets[key] = (
                        ("Cn", num)
                        if kind == "note"
                        else ("Ce", num)
                        if kind == "endnote"
                        else ("Cc", f"({num})" if val == "公式" else val + " " + num)
                    )
                elif kind == "bookmark":
                    self.bookmark_names[key] = val
                    self.targets[key] = ("", val)

    def start(self, p, name):
        self.marks += 1
        add(p._p, "bookmarkStart", id=self.marks, name=name)
        return self.marks

    def end(self, p, mark):
        add(p._p, "bookmarkEnd", id=mark)

    def runs(self, p, block, write_run):
        # Word's REF \n reads list numbering only. A typed chapter number
        # or bibliography label needs its own bookmark spanning the prefix.
        key = block.get("anchor")
        remaining = len(self.numbers.get(key, ""))
        number = self.start(p, "Cb" + key) if remaining else None
        labels = []
        for run in block["runs"]:
            if "paper" in run:
                kind, key, *_ = json.loads(run["paper"])
                if kind == "caption":
                    labels.append(self.start(p, "Cf" + key))
                self.write(p, run)
            elif remaining:
                text = run["t"]
                write_run(p, {"t": text[:remaining]})
                rest = text[remaining:]
                remaining = max(0, remaining - len(text))
                if not remaining:
                    self.end(p, number)
                if rest:
                    write_run(p, {"t": rest})
            else:
                write_run(p, run)
        for label in reversed(labels):
            self.end(p, label)

    def write(self, p, r):
        kind, key, val, *opts = json.loads(r["paper"])
        if kind == "note":
            mark = self.start(p, "Cn" + key)
            n = len(self.notes) - 1
            run = p.add_run()
            run.font.superscript = True
            add(run._r, "footnoteReference", id=n)
            self.end(p, mark)
            para = add(add(self.notes, "footnote", id=n), "p")
            run = add(para, "r")
            add(add(run, "rPr"), "vertAlign", val="superscript")
            add(run, "footnoteRef")
            t = add(add(para, "r"), "t")
            t.set(qn("xml:space"), "preserve")
            t.text = " " + val
        elif kind == "endnote":
            mark = self.start(p, "Ce" + key)
            n = len(self.endnotes) - 1
            run = p.add_run()
            run.font.superscript = True
            add(run._r, "endnoteReference", id=n)
            self.end(p, mark)
            para = add(add(self.endnotes, "endnote", id=n), "p")
            run = add(para, "r")
            add(add(run, "rPr"), "vertAlign", val="superscript")
            add(run, "endnoteRef")
            t = add(add(para, "r"), "t")
            t.set(qn("xml:space"), "preserve")
            t.text = " " + val
        elif kind == "caption":
            mark = self.start(p, "Cc" + key)
            self.counts[val] = n = self.counts.get(val, 0) + 1
            p.add_run("(" if val == "公式" else val + " ")
            field(p, "SEQ " + val + r" \* ARABIC", str(n))
            if val == "公式":
                p.add_run(")")
            self.end(p, mark)
        elif kind == "bookmark":
            mark = self.start(p, val)
            self.end(p, mark)
        elif kind == "field":
            result_txt = opts[0] if opts else ""
            is_locked = len(opts) > 1 and opts[1] == "1"
            field(p, val, result_txt or val, locked=is_locked)
        elif kind == "tof":
            if p._p.getparent() == self.doc.element.body:
                title = p.insert_paragraph_before(f"{key}目录", style="TOC Heading")
                title.paragraph_format.keep_with_next = True
                title.runs[0].bold = True
                title.runs[0].font.size = Pt(16)
                title.runs[0].font.color.rgb = RGBColor.from_string("222222")
            code = rf'TOC \c "{key}"'
            if opts[0] == "0":
                code += r" \n"
            if opts[1] == "1":
                code += r" \h"
            mark = self.start(p, "Cg" + val + str(self.marks))
            field(
                p,
                code,
                "\n".join(self.caption_entries.get(key, [])) or f"请更新{key}目录",
            )
            self.end(p, mark)
        elif kind == "toc":
            if p._p.getparent() == self.doc.element.body:
                title = p.insert_paragraph_before("目录", style="TOC Heading")
                title.paragraph_format.keep_with_next = True
                title.runs[0].bold = True
                title.runs[0].font.size = Pt(16)
                title.runs[0].font.color.rgb = RGBColor.from_string("222222")
            code = rf'TOC \o "1-{key}" \u'
            if opts[0] == "0":
                code += r" \n"
            if opts[1] == "1":
                code += r" \h"
            mark = self.start(p, "Ct" + val + str(self.marks))
            field(
                p,
                code,
                "\n".join(t for level, t in self.headings if level <= int(key))
                or "请更新目录",
            )
            self.end(p, mark)
        else:
            prefix, result = self.targets.get(key, ("Ch", "错误！未找到引用源。"))
            if key in self.captions and val == "text":
                prefix = "Cf"
                result += self.captions[key]
            if key in self.numbers and val == "number":
                prefix = "Cb"
                result = self.numbers[key]
            ref_target = (
                self.bookmark_names[key] if key in self.bookmark_names else prefix + key
            )
            code = (
                "PAGEREF"
                if val == "page"
                else "NOTEREF"
                if prefix in ("Cn", "Ce")
                else "REF"
            )
            switch = r" \n" if val == "number" and prefix == "Ch" else ""
            if opts[0] == "1":
                switch += r" \h"
            field(p, f"{code} {ref_target}{switch}", "?" if val == "page" else result)

    def finish(self):
        package = self.doc.part.package
        if len(self.notes) > 2:
            part = Part(
                PackURI("/word/footnotes.xml"),
                CT.WML_FOOTNOTES,
                etree.tostring(self.notes, encoding="UTF-8", xml_declaration=True),
                package,
            )
            self.doc.part.relate_to(part, RT.FOOTNOTES)
        if len(self.endnotes) > 2:
            epart = Part(
                PackURI("/word/endnotes.xml"),
                CT.WML_ENDNOTES,
                etree.tostring(self.endnotes, encoding="UTF-8", xml_declaration=True),
                package,
            )
            self.doc.part.relate_to(epart, RT.ENDNOTES)


def pack(data):
    return json.dumps(data, ensure_ascii=False, separators=(",", ":"))


def read_styles(doc, page, align):
    for n in range(1, 7):
        name = f"Heading {n}"
        if name not in doc.styles:
            continue
        style = doc.styles[name]
        fmt = style.paragraph_format
        font = style.font
        if font.size is None or (fmt.alignment is None and fmt.line_spacing is None):
            continue
        names = style.element.xpath("./w:rPr/w:rFonts/@w:eastAsia")
        family = names[0] if names else font.name
        if not family or not re.fullmatch(RUN["font"], family):
            continue
        level = style.element.xpath("./w:pPr/w:outlineLvl/@w:val")
        lvl = int(level[0]) + 1 if level and level[0].isdigit() else n

        def pts(v):
            return str(min(120, max(0, round(v.pt)))) if v else "0"

        a = next((k for k, v in align.items() if v == fmt.alignment), "left")
        page[f"h{n}"] = pack(
            [
                family,
                str(min(99, max(1, round(font.size.pt)))),
                "#" + str(font.color.rgb or "000000").lower(),
                "1" if font.bold else "0",
                a,
                pts(fmt.space_before),
                pts(fmt.space_after),
                str(lvl if lvl <= 6 else 0),
                pts(fmt.left_indent),
                "1" if font.italic else "0",
                f"{fmt.line_spacing:g}" if fmt.line_spacing in (1, 1.5, 2) else "1.5",
            ]
        )


class PaperReader:
    """Replace supported fields by one atom, never evaluate instructions."""

    def __init__(self, doc, page, align, warnings):
        read_styles(doc, page, align)
        self.fields = {}
        self.anchors = {}
        self.skip = set()
        notes = {}
        endnotes = {}
        for rel in doc.part.rels.values():
            if rel.is_external:
                continue
            if rel.reltype == RT.FOOTNOTES:
                root = etree.fromstring(
                    rel.target_part.blob,
                    etree.XMLParser(resolve_entities=False, no_network=True),
                )
                for item in root.findall(qn("w:footnote")):
                    text = "".join(t.text or "" for t in item.iter(qn("w:t"))).strip()
                    if len(text) > 800:
                        warnings.add("脚注仅保留前 800 字")
                    notes[item.get(qn("w:id"))] = text[:800]
            elif rel.reltype == RT.ENDNOTES:
                root = etree.fromstring(
                    rel.target_part.blob,
                    etree.XMLParser(resolve_entities=False, no_network=True),
                )
                for item in root.findall(qn("w:endnote")):
                    text = "".join(t.text or "" for t in item.iter(qn("w:t"))).strip()
                    if len(text) > 800:
                        warnings.add("尾注仅保留前 800 字")
                    endnotes[item.get(qn("w:id"))] = text[:800]
        body = doc.element.body
        # Native automatic tables are often wrapped in a block content control.
        # Unwrap only TOCs. The editor supplies its own title.
        for control in body.xpath("./w:sdt"):
            paragraphs = control.xpath("./w:sdtContent/w:p")
            codes = control.xpath("./w:sdtContent/w:p/w:r/w:instrText/text()")
            if not any(re.match(r"^\s*TOC\b", code, re.IGNORECASE) for code in codes):
                continue
            for para in paragraphs:
                if para.xpath("./w:pPr/w:pStyle[@w:val='TOCHeading']"):
                    continue
                control.addprevious(para)
        blocks = list(body.xpath(".//w:p"))
        toc_titles = {s.style_id for s in doc.styles if s.name == "TOC Heading"}
        bookmarks = {}
        seen_user_bookmarks = set()
        for i, p in enumerate(blocks):
            for bnode in p.findall(qn("w:bookmarkStart")):
                name = bnode.get(qn("w:name"), "")
                if re.fullmatch(r"Ch[A-Za-z]\w{0,35}", name, re.ASCII):
                    self.anchors[p] = name[2:]
                    bookmarks[name] = self.anchors[p]
                elif re.fullmatch(r"_Ref\d{1,20}", name) and p.xpath(
                    "./w:pPr/w:pStyle"
                ):
                    self.anchors.setdefault(p, f"Heading{i}")
                    bookmarks[name] = self.anchors[p]
                elif (
                    re.fullmatch(
                        r"[A-Za-z\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]{0,39}",
                        name,
                    )
                    and not re.match(r"^(?:Ch|Cc|Cn|Ce|Cf|Cb|Ct|Cg)", name)
                    and name.lower() not in seen_user_bookmarks
                ):
                    seen_user_bookmarks.add(name.lower())
                    uid = f"Bm{i}_{len(seen_user_bookmarks)}"
                    if self.atom(bnode, ["bookmark", uid, name], warnings):
                        bookmarks[name] = uid
        # Only consume a cached result once the matching end has been found.
        stack = []
        for i, p in enumerate(blocks):
            marks = {}
            for node in p:
                if node.tag == qn("w:bookmarkStart"):
                    marks[node.get(qn("w:id"))] = node.get(qn("w:name"), "")
                if node.tag == qn("w:bookmarkEnd"):
                    marks.pop(node.get(qn("w:id")), None)
                mark = next(
                    (
                        n
                        for n in reversed(marks.values())
                        if n.startswith(("Cn", "Ce", "Cc", "Ct", "Cg"))
                    ),
                    "",
                )
                foot = node.find(qn("w:footnoteReference"))
                if foot is not None:
                    key = foot.get(qn("w:id"))
                    if notes.get(key):
                        uid = (
                            mark[2:]
                            if mark.startswith("Cn")
                            else f"Note{i}_{len(self.fields)}"
                        )
                        self.atom(node, ["note", uid, notes[key]], warnings)
                    else:
                        warnings.add("缺少脚注正文")
                end_ref = node.find(qn("w:endnoteReference"))
                if end_ref is not None:
                    key = end_ref.get(qn("w:id"))
                    if endnotes.get(key):
                        uid = (
                            mark[2:]
                            if mark.startswith("Ce")
                            else f"End{i}_{len(self.fields)}"
                        )
                        self.atom(node, ["endnote", uid, endnotes[key]], warnings)
                    else:
                        warnings.add("缺少尾注正文")
                if node.tag == qn("w:fldSimple"):
                    d = self.decode(node.get(qn("w:instr"), ""), mark, bookmarks)
                    if d:
                        self.atom(node, d, warnings)
                tag = node.find(qn("w:fldChar"))
                flag = tag.get(qn("w:fldCharType")) if tag is not None else ""
                if flag == "begin":
                    locked = tag.get(qn("w:fldLock")) in ("1", "true")
                    stack.append([i, node, mark, "", "", False, locked])
                elif flag == "separate" and stack:
                    stack[-1][5] = True
                elif flag == "end" and stack:
                    start, first, name, code, res_txt, _, is_locked = stack.pop()
                    if stack:
                        continue
                    data = self.decode(code, name, bookmarks, res_txt, is_locked)
                    if not data or (start != i and data[0] not in ("toc", "tof")):
                        continue
                    if start != i and any(
                        x.getparent() != body for x in blocks[start : i + 1]
                    ):
                        continue
                    if not self.atom(first, data, warnings):
                        continue
                    if data[0] in ("toc", "tof") and start:
                        prev = blocks[start - 1]
                        styles = prev.xpath("./w:pPr/w:pStyle/@w:val")
                        expected_title = (
                            "目录" if data[0] == "toc" else f"{data[1]}目录"
                        )
                        if (
                            styles
                            and styles[0] in toc_titles
                            and "".join(prev.xpath("./w:r/w:t/text()")).strip()
                            == expected_title
                        ):
                            self.skip.add(prev)
                    for j in range(start, i + 1):
                        para = blocks[j]
                        nodes = list(para)
                        lo = nodes.index(first) + 1 if j == start else 0
                        hi = nodes.index(node) + 1 if j == i else len(nodes)
                        for cached in nodes[lo:hi]:
                            self.fields[cached] = None
                        if j != start and all(
                            x.tag == qn("w:bookmarkEnd") for x in nodes[hi:]
                        ):
                            self.skip.add(para)
                    if data[0] == "caption":
                        before = first.getprevious()
                        after = node.getnext()
                        if (
                            before is not None
                            and before.tag == qn("w:r")
                            and "".join(t.text or "" for t in before.iter(qn("w:t")))
                            == " "
                        ):
                            self.fields[before] = None
                            before = before.getprevious()

                        if before is not None and "".join(
                            t.text or "" for t in before.iter(qn("w:t"))
                        ).strip() in ("图", "表", "("):
                            self.fields[before] = None
                        if (
                            after is not None
                            and "".join(t.text or "" for t in after.iter(qn("w:t")))
                            == ")"
                        ):
                            self.fields[after] = None
                elif stack:
                    if stack[-1][5]:
                        stack[-1][4] += "".join(
                            t.text or "" for t in node.findall(qn("w:t"))
                        )
                    else:
                        stack[-1][3] += "".join(
                            t.text or "" for t in node.findall(qn("w:instrText"))
                        )

    def atom(self, node, data, warnings):
        try:
            validate_paper(pack(data))
        except ValueError:
            warnings.add("部分域无法识别，保留可用的显示文字")
            return False
        self.fields[node] = {"t": "\ufffc", "paper": pack(data)}
        return True

    @staticmethod
    def decode(code, mark, bookmarks, cached_result="", locked=False):
        tokens = code.strip().split()
        if not tokens:
            return
        op = tokens[0].upper()
        link = "1" if "\\h" in tokens else "0"
        if op in ("DATE", "NUMPAGES", "NUMWORDS", "TITLE", "FILENAME", "AUTHOR"):
            uid = f"Fld{abs(hash((op, cached_result, locked))) % 1000000}"
            return ["field", uid, op, cached_result.strip()[:300], "1" if locked else "0"]
        if op == "TOC":
            cap = re.search(r'\\c\s+"?(图|表|公式)"?', code)
            if cap:
                leader = re.match(r"Cg(dots|line|none)", mark)
                return [
                    "tof",
                    cap[1],
                    leader[1] if leader else "dots",
                    "0" if "\\n" in tokens else "1",
                    link,
                ]
            depth = re.search(r"1-([1-6])", code)
            leader = re.match(r"Ct(dots|line|none)", mark)
            return [
                "toc",
                depth[1] if depth else "3",
                leader[1] if leader else "dots",
                "0" if "\\n" in tokens else "1",
                link,
            ]
        if len(tokens) < 2:
            return
        name = tokens[1].strip('"')
        if op == "SEQ" and mark.startswith("Cc") and name in ("表", "图", "公式"):
            return ["caption", mark[2:], name]
        if op in ("REF", "PAGEREF", "NOTEREF"):
            key = bookmarks.get(
                name,
                name[2:]
                if name.startswith(("Ch", "Cc", "Cn", "Ce", "Cf", "Cb"))
                else "",
            )
            if key:
                mode = (
                    "page"
                    if op == "PAGEREF"
                    else "number"
                    if "\\n" in tokens
                    or op == "NOTEREF"
                    or name.startswith(("Cc", "Cb"))
                    else "text"
                )
                return ["ref", key, mode, link]
