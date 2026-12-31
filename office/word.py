"""Canonical Word paragraphs and runs. Offsets in storage count Unicode code points."""

import base64
import io
import json
import re

from PIL import Image

from .equation import decode

PAGE = {"w": 794, "h": 1123, "top": 96, "bottom": 96, "left": 120, "right": 120}
PAGE_FORMATS = {
    "lowerRoman",
    "upperRoman",
    "lowerLetter",
    "upperLetter",
    "numberInDash",
}
PAGE_OPT = {
    *(f"h{i}" for i in range(1, 7)),
    "pageTotal",
    "pageStart",
    "pageFormat",
    "header",
    "footer",
    "diffFirst",
    "diffOddEven",
    "headerFirst",
    "footerFirst",
    "headerEven",
    "footerEven",
    "pageNum",
    "watermark",
    "bg",
    "cols",
    "colGap",
    "colRule",
    "tabStop",
    "sections",
    "headingNum",
    "customStyles",
    "fnFmt",
    "enFmt",
    "fnStart",
    "enStart",
    "citeStyle",
}
PARA = {
    "anchor": r"[A-Za-z][A-Za-z0-9_]{0,35}",
    "span": r"[2-9]|1[0-6]",
    "vmerge": r"restart|continue",
    "rowH": r"[1-9]\d{1,2}",
    "colW": r"[1-9]\d{1,2}",
    "tblFit": r"window|content|fixed",
    "tblHeader": "1",
    "align": "left|right|center|justify",
    "style": r"h[1-6]|compact|quote|cs_[a-z0-9]{1,12}",
    "list": "bullet|number",
    "listStyle": "disc|circle|square|decimal|alpha|roman|cjk",
    "listStart": r"[1-9]\d{0,3}",
    "break": "1",
    "colBreak": "1",
    "secBreak": "nextPage|continuous",
    "keepNext": "1|0",
    "keepLines": "1|0",
    "widow": "1|0",
    "indent": r"\d{1,3}",
    "rightIndent": r"\d{1,3}",
    "first": r"-?\d{1,3}",
    "lineRule": r"auto|atLeast|exact",
    "line": r"[1-9]\d{0,2}(?:\.\d{1,2})?|0\.\d+",
    "before": r"\d{1,3}",
    "after": r"\d{1,3}",
    "contextual": "1|0",
    "tabs": r"[^\x00-\x1f]{1,300}",
    "cell": r"[1-9]\d?/[1-9]\d?",
    "shading": "#[0-9a-fA-F]{6}",
    "border": "bottom|box|left",
}
RUN = {
    "paper": r".{1,4096}",
    "math": r".{1,4096}",
    "cite": r".{1,2000}",
    "wrap": r"left|right|block|behind|front",
    "alt": r"[^\x00-\x1f\ud800-\udfff\ufffe\uffff]{1,180}",
    "img": r"data:image/(?:png|jpeg);base64,[a-zA-Z0-9+/]+=*",
    "width": r"[1-9]\d{0,2}",
    "height": r"[1-9]\d{0,2}",
    "lock": r"0|1",
    "px": r"-?\d{1,4}",
    "py": r"-?\d{1,4}",
    "rot": r"-?(?:360|[12]?\d{1,2}|3[0-5]\d)",
    "crop": r"\d{1,2},\d{1,2},\d{1,2},\d{1,2}",
    "transp": r"[1-9]\d?",
    "imgBorder": r"#[0-9a-fA-F]{6}:[1-6]",
    "imgAlign": r"left|center|right",
    "imgAnchor": r"text|page",
    "bold": "1|0",
    "italic": "1|0",
    "underline": "1|0",
    "strike": "1|0",
    "script": "sup|sub",
    "color": "#[0-9a-fA-F]{6}",
    "fill": "#[0-9a-fA-F]{6}",
    "font": r"[\w .()（）+\-]{1,80}",
    "size": r"[1-9]\d?(?:\.5)?|1[0-4]\d(?:\.5)?",
    "link": r"(?:https?://[^\s<>\"']{1,500}|mailto:[^\s<>\"'@]+@[^\s<>\"']{1,200})",
}
LABELS = {
    "paper": "脚注或域",
    "anchor": "引用目标",
    "math": "公式",
    "cite": "引文",
    "span": "合并单元格",
    "vmerge": "纵向合并",
    "rowH": "行高",
    "colW": "列宽",
    "tblFit": "表格自动调整",
    "tblHeader": "重复标题行",
    "wrap": "文字环绕",
    "alt": "替换文字",
    "img": "图片",
    "width": "图片宽度",
    "height": "图片高度",
    "lock": "锁定纵横比",
    "px": "水平位置",
    "py": "垂直位置",
    "rot": "图片旋转",
    "crop": "图片裁剪",
    "transp": "图片透明度",
    "imgBorder": "图片边框",
    "imgAlign": "图片对齐",
    "imgAnchor": "图片定位锚点",
    "align": "对齐",
    "style": "段落样式",
    "list": "列表",
    "listStyle": "列表样式",
    "listStart": "编号起始值",
    "break": "分页",
    "colBreak": "分栏符",
    "secBreak": "分节符",
    "keepNext": "与下段同页",
    "keepLines": "段中不分页",
    "widow": "孤行控制",
    "indent": "缩进",
    "rightIndent": "右侧缩进",
    "first": "首行缩进",
    "lineRule": "行距规则",
    "line": "行距",
    "contextual": "同样式段落间距",
    "tabs": "制表位",
    "before": "段前",
    "after": "段后",
    "cell": "表格",
    "shading": "段落底纹",
    "border": "段落边框",
    "bold": "加粗",
    "italic": "斜体",
    "underline": "下划线",
    "strike": "删除线",
    "script": "上下标",
    "color": "文字颜色",
    "fill": "高亮",
    "font": "字体",
    "size": "字号",
    "link": "超链接",
}


def require(ok):
    if not ok:
        raise ValueError("文档格式不支持或超出限制")


def encode(model):
    return json.dumps(model, ensure_ascii=False, separators=(",", ":"), sort_keys=True)


def plain(text, styles=None):
    default = {
        k[5:]: v for k, v in (styles or {}).items() if k.startswith("body@") and v
    }
    return {
        "page": PAGE.copy(),
        "blocks": [
            {
                **({"align": default["align"]} if "align" in default else {}),
                "runs": [{"t": t, **{k: v for k, v in default.items() if k in RUN}}]
                if t
                else [],
            }
            for t in text.split("\n")
        ],
    }


def text_of(model):
    return "\n".join("".join(r["t"] for r in p["runs"]) for p in model["blocks"])


def paper_values(value):
    try:
        data = json.loads(value)
    except (ValueError, RecursionError):
        raise ValueError("论文对象格式无效") from None
    require(
        isinstance(data, list)
        and all(
            isinstance(x, str)
            and not re.search(r"[\x00-\x1f\ud800-\udfff\ufffe\uffff]", x)
            for x in data
        )
    )
    return data


def validate_paper(value):
    d = paper_values(value)
    require(3 <= len(d) <= 5)
    kind, key, text, *opts = d
    if kind == "toc":
        require(
            key in ("1", "2", "3", "4", "5", "6") and text in ("dots", "line", "none")
        )
        require(len(opts) == 2 and all(x in ("0", "1") for x in opts))
        return
    if kind == "tof":
        require(
            key in ("图", "表", "公式") and text in ("dots", "line", "none")
        )
        require(len(opts) == 2 and all(x in ("0", "1") for x in opts))
        return
    require(re.fullmatch(PARA["anchor"], key))
    if kind in ("note", "endnote"):
        require(not opts and 0 < len(text) <= 800)
    elif kind == "caption":
        require(not opts and text in ("图", "表", "公式"))
    elif kind == "bookmark":
        require(
            not opts
            and re.fullmatch(r"[A-Za-z\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]{0,39}", text)
            and not re.match(r"^(?:Ch|Cc|Cn|Ce|Cf|Cb|Ct|Cg)", text)
        )
    elif kind == "field":
        require(
            text in ("DATE", "NUMPAGES", "NUMWORDS", "TITLE", "FILENAME", "AUTHOR")
            and len(opts) == 2
            and len(opts[0]) <= 300
            and opts[1] in ("0", "1")
        )
    else:
        require(
            kind == "ref"
            and text in ("text", "page", "number")
            and opts in (["0"], ["1"])
        )


def validate(model):
    require(type(model) is dict and set(model) == {"page", "blocks"})
    pg = model["page"]
    require(
        type(pg) is dict
        and PAGE.keys() <= pg.keys()
        and set(pg) <= PAGE.keys() | PAGE_OPT
    )
    require(all(type(pg[k]) is int and 0 <= pg[k] <= 2400 for k in PAGE))
    for k in PAGE_OPT:
        if k in pg:
            v = pg[k]
            require(type(v) is str and not re.search(r"[\x00-\x1f]", v))
            if re.fullmatch("h[1-6]", k):
                d = paper_values(v)
                require(len(d) == 11)
                (
                    font,
                    size,
                    colour,
                    bold,
                    align,
                    before,
                    after,
                    level,
                    indent,
                    italic,
                    spacing,
                ) = d
                require(italic in ("0", "1") and spacing in ("1", "1.5", "2"))
                require(
                    re.fullmatch(RUN["font"], font)
                    and re.fullmatch(r"[1-9][0-9]?", size)
                )
                require(re.fullmatch(r"#[0-9a-fA-F]{6}", colour) and bold in ("0", "1"))
                require(
                    align in ("left", "center", "right", "justify")
                    and level in ("0", "1", "2", "3", "4", "5", "6")
                )
                require(
                    all(
                        re.fullmatch(r"[0-9]{1,3}", n) and int(n) <= 120
                        for n in (before, after, indent)
                    )
                )
            elif k in (
                "header",
                "footer",
                "headerFirst",
                "footerFirst",
                "headerEven",
                "footerEven",
            ):
                require(len(v) <= 200)
            elif k in ("diffFirst", "diffOddEven"):
                require(v in ("", "1"))
            elif k == "watermark":
                require(len(v) <= 40)
            elif k == "pageNum":
                require(not v or re.fullmatch(r"(top|bottom)-(left|center|right)", v))
            elif k == "pageFormat":
                require(v in PAGE_FORMATS)
            elif k == "pageTotal":
                require(v == "1")
            elif k == "pageStart":
                require(re.fullmatch(r"[1-9][0-9]{0,4}", v) and int(v) <= 32767)
            elif k == "bg":
                require(not v or re.fullmatch(r"#[0-9a-fA-F]{6}", v))
            elif k == "cols":
                require(v in ("", "1", "2", "3", "left", "right"))
            elif k == "colGap":
                require(re.fullmatch(r"\d{2,3}", v) and 12 <= int(v) <= 120)
            elif k == "colRule":
                require(v in ("", "1"))
            elif k == "tabStop":
                require(re.fullmatch(r"\d{2,3}", v) and 16 <= int(v) <= 240)
            elif k == "sections":
                try:
                    sec_list = json.loads(v)
                except (ValueError, RecursionError):
                    raise ValueError("分节设置格式无效") from None
                require(isinstance(sec_list, list) and len(sec_list) <= 20)
                allowed_sec = {
                    "w",
                    "h",
                    "cols",
                    "colGap",
                    "colRule",
                    "linkHeader",
                    "header",
                    "footer",
                    "pageFormat",
                    "pageStart",
                    "pageNum",
                }
                for sec in sec_list:
                    require(isinstance(sec, dict) and set(sec) <= allowed_sec)
                    for sk, sv in sec.items():
                        if sk in ("w", "h"):
                            require(type(sv) is int and 360 <= sv <= 2400)
                        else:
                            require(
                                isinstance(sv, str)
                                and not re.search(r"[\x00-\x1f]", sv)
                            )
                            if sk == "cols":
                                require(sv in ("", "1", "2", "3", "left", "right"))
                            elif sk == "colGap":
                                require(
                                    not sv
                                    or (
                                        re.fullmatch(r"\d{2,3}", sv)
                                        and 12 <= int(sv) <= 120
                                    )
                                )
                            elif sk in ("colRule", "linkHeader"):
                                require(sv in ("", "0", "1"))
                            elif sk in ("header", "footer"):
                                require(len(sv) <= 200)
                            elif sk == "pageFormat":
                                require(not sv or sv in PAGE_FORMATS or sv == "decimal")
                            elif sk == "pageStart":
                                require(
                                    not sv
                                    or (
                                        re.fullmatch(r"[1-9][0-9]{0,4}", sv)
                                        and int(sv) <= 32767
                                    )
                                )
                            elif sk == "pageNum":
                                require(
                                    not sv
                                    or re.fullmatch(
                                        r"(top|bottom)-(left|center|right)", sv
                                    )
                                )
            elif k == "headingNum":
                require(v in ("", "decimal", "chapter", "roman"))
            elif k in ("fnFmt", "enFmt"):
                require(v in ("", "decimal", "lowerRoman", "upperRoman", "lowerLetter"))
            elif k in ("fnStart", "enStart"):
                require(not v or (re.fullmatch(r"[1-9]\d{0,2}", v) and int(v) <= 999))
            elif k == "citeStyle":
                require(v in ("", "author-year", "numeric"))
            elif k == "customStyles":
                try:
                    cstyles = json.loads(v)
                except (ValueError, RecursionError):
                    raise ValueError("自定义样式格式无效") from None
                require(isinstance(cstyles, list) and len(cstyles) <= 16)
                seen_cs = set()
                for cs in cstyles:
                    require(
                        isinstance(cs, dict)
                        and set(cs)
                        <= {
                            "id",
                            "name",
                            "font",
                            "size",
                            "color",
                            "bold",
                            "italic",
                            "align",
                            "before",
                            "after",
                            "indent",
                            "line",
                        }
                    )
                    cid = cs.get("id", "")
                    cname = cs.get("name", "")
                    require(
                        isinstance(cid, str)
                        and re.fullmatch(r"cs_[a-z0-9]{1,12}", cid)
                        and cid not in seen_cs
                        and isinstance(cname, str)
                        and 0 < len(cname.strip()) <= 40
                        and not re.search(r"[\x00-\x1f]", cname)
                    )
                    seen_cs.add(cid)
                    if cs.get("font"):
                        require(re.fullmatch(RUN["font"], cs["font"]))
                    if cs.get("size"):
                        require(re.fullmatch(RUN["size"], cs["size"]))
                    if cs.get("color"):
                        require(re.fullmatch(r"#[0-9a-fA-F]{6}", cs["color"]))
                    if cs.get("bold"):
                        require(cs["bold"] in ("0", "1"))
                    if cs.get("italic"):
                        require(cs["italic"] in ("0", "1"))
                    if cs.get("align"):
                        require(cs["align"] in ("left", "center", "right", "justify"))
                    for spk in ("before", "after", "indent"):
                        if cs.get(spk):
                            require(re.fullmatch(r"\d{1,3}", cs[spk]) and int(cs[spk]) <= 120)
                    if cs.get("line"):
                        require(cs["line"] in ("1", "1.15", "1.5", "2"))
    require(
        pg["w"] - pg["left"] - pg["right"] >= 200
        and pg["h"] - pg["top"] - pg["bottom"] >= 240
    )
    rows = model["blocks"]
    require(type(rows) is list and 0 < len(rows) <= 3000)
    col = cols = 0
    grid_width = 0
    table_cols = 0
    active_v: dict[int, int] = {}
    next_v: dict[int, int] = {}
    row_has_cont = False
    targets = set()
    bookmark_names = set()
    for p in rows:
        require(type(p) is dict and type(p.get("runs")) is list)
        for k, v in p.items():
            if k != "runs":
                require(k in PARA and type(v) is str and re.fullmatch(PARA[k], v))
        if "listStart" in p:
            require(p.get("list") == "number" and 1 <= int(p["listStart"]) <= 9999)
        if "rightIndent" in p:
            require(0 <= int(p["rightIndent"]) <= 480)
        if "line" in p:
            lv = float(p["line"])
            if p.get("lineRule") in ("atLeast", "exact"):
                require(6.0 <= lv <= 120.0)
            else:
                require(0.5 <= lv <= 6.0)
        if "tabs" in p:
            entries = p["tabs"].split(";")
            require(1 <= len(entries) <= 12)
            for item in entries:
                parts = item.split(":")
                require(len(parts) == 3)
                pos_s, al, ld = parts
                require(
                    re.fullmatch(r"\d{2,3}", pos_s)
                    and 16 <= int(pos_s) <= 900
                    and al in ("left", "center", "right", "decimal")
                    and ld in ("none", "dot", "dash", "line")
                )
        if p.get("anchor"):
            require(p["anchor"] not in targets)
            targets.add(p["anchor"])
        if p.get("cell"):
            require("colBreak" not in p and "secBreak" not in p)
            n, total = map(int, p["cell"].split("/"))
            require(n == col + 1 and n <= total <= 16 and (not col or cols == total))
            if n == 1:
                active_v = next_v
                next_v = {}
                grid_width = 0
                row_has_cont = False
            offset = grid_width
            span = int(p.get("span", "1"))
            if "rowH" in p:
                require(20 <= int(p["rowH"]) <= 600)
            if "colW" in p:
                require(30 <= int(p["colW"]) <= 800)
            vm = p.get("vmerge")
            if vm == "continue":
                require(active_v.get(offset) == span and not p["runs"])
                next_v[offset] = span
                row_has_cont = True
            elif vm == "restart":
                next_v[offset] = span
            grid_width += span
            require(grid_width <= 16)
            cols = total
            col = n % cols
            if col == 0:
                if table_cols and table_cols != grid_width:
                    require(not row_has_cont)
                table_cols = grid_width
        else:
            require(
                not col
                and "span" not in p
                and "vmerge" not in p
                and "rowH" not in p
                and "colW" not in p
                and "tblFit" not in p
                and "tblHeader" not in p
            )
            table_cols = 0
            active_v = {}
            next_v = {}
        for r in p["runs"]:
            require(
                type(r) is dict
                and type(r.get("t")) is str
                and r["t"]
                and not re.search(
                    r"[\x00-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]", r["t"]
                )
            )
            if "img" in r:
                require(
                    r["t"] == "\ufffc" and type(r["img"]) is str and "," in r["img"]
                )
                try:
                    with Image.open(
                        io.BytesIO(
                            base64.b64decode(r["img"].split(",", 1)[1], validate=True)
                        ),
                        formats=["PNG", "JPEG"],
                    ) as pic:
                        require(pic.width * pic.height <= 16000000)
                        pic.verify()
                except Exception as exc:
                    raise ValueError("图片无效") from exc
            for k, v in r.items():
                if k != "t":
                    require(k in RUN and type(v) is str and re.fullmatch(RUN[k], v))
            if "paper" in r:
                require(len(r) == 2 and r["t"] == "\ufffc")
                validate_paper(r["paper"])
                kind, key, val, *_ = paper_values(r["paper"])
                if kind in ("note", "endnote", "caption", "bookmark"):
                    require(key not in targets)
                    targets.add(key)
                if kind == "bookmark":
                    bm_key = val.lower()
                    require(bm_key not in bookmark_names)
                    bookmark_names.add(bm_key)
            if "math" in r or "cite" in r:
                require(r["t"] == "\ufffc" and len(r) == 2)
                if "math" in r:
                    decode(r["math"])
                else:
                    try:
                        fields = json.loads(r["cite"])
                    except (ValueError, RecursionError):
                        raise ValueError("引文格式无效") from None
                    require(
                        isinstance(fields, list)
                        and len(fields) == 4
                        and all(
                            isinstance(x, str)
                            and len(x) <= 180
                            and not re.search(
                                r"[\x00-\x1f\ud800-\udfff\ufffe\uffff]", x
                            )
                            for x in fields
                        )
                        and all(fields[:3])
                    )
            if any(
                k in r
                for k in (
                    "wrap",
                    "alt",
                    "height",
                    "lock",
                    "px",
                    "py",
                    "rot",
                    "crop",
                    "transp",
                    "imgBorder",
                    "imgAlign",
                    "imgAnchor",
                )
            ):
                require("img" in r)
            if "transp" in r:
                require(1 <= int(r["transp"]) <= 95)
            if "crop" in r:
                ct, cr, cb, cl = map(int, r["crop"].split(","))
                require(ct + cb < 90 and cl + cr < 90)
            if "px" in r:
                require(-1200 <= int(r["px"]) <= 1200)
            if "py" in r:
                require(-1200 <= int(r["py"]) <= 1200)
    require(
        not col
        and len(text_of(model)) <= 50000
        and len(encode(model).encode()) <= 440000
    )
    return model


def tokens(model):
    out = []
    for p in model["blocks"]:
        out.append((None, {k: v for k, v in p.items() if k != "runs"}))
        for r in p["runs"]:
            style = {k: v for k, v in r.items() if k != "t"}
            out.extend((c, style) for c in r["t"])
    return out


def rebuild(page, items):
    blocks = []
    last = None
    for c, attrs in items:
        if c is None:
            blocks.append({**attrs, "runs": []})
            last = None
        else:
            require(blocks)
            if attrs != last or any(
                k in attrs for k in ("img", "math", "cite", "paper")
            ):
                blocks[-1]["runs"].append({**attrs, "t": ""})
                last = attrs
            blocks[-1]["runs"][-1]["t"] += c
    return validate({"blocks": blocks, "page": page})


def rebase(base, local, remote, merge):
    # Page setup and text have independent baselines. Mark-only edits also
    # participate in the overlap check, so no formatting can be silently lost.
    page = remote["page"].copy()
    for k in set(base["page"]) | set(local["page"]):
        bv, lv, rv = base["page"].get(k), local["page"].get(k), page.get(k)
        if lv != bv:
            require(rv in (lv, bv))
            if lv is None:
                page.pop(k, None)
            else:
                page[k] = lv
    a, b, c = map(tokens, (base, local, remote))
    return rebuild(page, c if a == b else b if a == c else merge(a, b, c))


def describe(old, new):
    changes = []
    if old["page"] != new["page"]:
        changes.append(
            "标题样式"
            if any(
                old["page"].get(f"h{i}") != new["page"].get(f"h{i}")
                for i in range(1, 7)
            )
            else "页面设置"
        )
    if len(old["blocks"]) != len(new["blocks"]):
        changes.append("段落结构")
    for i, (a, b) in enumerate(zip(old["blocks"], new["blocks"]), 1):
        if a == b:
            continue
        keys = [k for k in PARA if a.get(k) != b.get(k)]
        if "".join(r["t"] for r in a["runs"]) == "".join(r["t"] for r in b["runs"]):
            for k in RUN:
                if [r.get(k, "") for r in a["runs"] if k in r] != [
                    r.get(k, "") for r in b["runs"] if k in r
                ]:
                    keys.append(k)
            if not keys and a["runs"] != b["runs"]:
                keys = list({k for r in b["runs"] + a["runs"] for k in r if k in RUN})
        if keys:
            changes.append(f"第 {i} 段 · " + "、".join(LABELS[k] for k in keys))
        if len(changes) >= 4:
            break
    return "；".join(changes)
