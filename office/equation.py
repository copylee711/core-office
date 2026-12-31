"""A small, validated Office Math tree. Never store or replay arbitrary XML."""

import json
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

NARY_CHARS = {
    "sum": "∑",
    "prod": "∏",
    "coprod": "∐",
    "union": "⋃",
    "inter": "⋂",
    "integral": "∫",
    "iint": "∬",
    "iiint": "∭",
    "oint": "∮",
}
NARY_BY_CHAR = {v: k for k, v in NARY_CHARS.items()}

DELIM_PAIRS = {
    "dParen": ("(", ")"),
    "dBrack": ("[", "]"),
    "dBrace": ("{", "}"),
    "dAngle": ("⟨", "⟩"),
    "dAbs": ("|", "|"),
    "dNorm": ("‖", "‖"),
}
DELIM_BY_PAIR = {v: k for k, v in DELIM_PAIRS.items()}

ACCENT_CHARS = {
    "accDot": "˙",
    "accDdot": "¨",
    "accHat": "̂",
    "accVec": "⃗",
    "accTilde": "̃",
}
ACCENT_BY_CHAR = {
    "˙": "accDot",
    "\u0307": "accDot",
    "¨": "accDdot",
    "\u0308": "accDdot",
    "̂": "accHat",
    "^": "accHat",
    "⃗": "accVec",
    "→": "accVec",
    "̃": "accTilde",
    "~": "accTilde",
}

SLOTS = {
    "matrix2": ("e",) * 4,
    "matrix3": ("e",) * 9,
    **{k: ("sub", "sup", "e") for k in NARY_CHARS},
    "f": ("num", "den"),
    "fSkw": ("num", "den"),
    "fLin": ("num", "den"),
    "sSup": ("e", "sup"),
    "sSub": ("e", "sub"),
    "sSubSup": ("e", "sub", "sup"),
    "sPre": ("sub", "sup", "e"),
    "rad": ("deg", "e"),
    **{k: ("e",) for k in DELIM_PAIRS},
    **{k: ("e",) for k in ACCENT_CHARS},
    "barTop": ("e",),
    "barBot": ("e",),
    "func": ("fName", "e"),
    "limLow": ("e", "lim"),
    "limUpp": ("e", "lim"),
}


def decode(source):
    try:
        data = json.loads(source)
    except (RecursionError, TypeError, ValueError):
        raise ValueError("公式格式错误") from None

    def check(row, depth):
        if not isinstance(row, list) or depth > 12:
            raise ValueError("公式结构无效")
        for item in row:
            if (
                isinstance(item, str)
                and item
                and not re.search(r"[\x00-\x1f\ud800-\udfff\ufffe\uffff]", item)
            ):
                continue
            if not (
                isinstance(item, list)
                and item
                and isinstance(item[0], str)
                and item[0] in SLOTS
                and len(item) == 1 + len(SLOTS[item[0]])
            ):
                raise ValueError("公式结构无效")
            for arg in item[1:]:
                check(arg, depth + 1)

    check(data, 0)
    if not data:
        raise ValueError("公式为空")
    return data


def write_math(source):
    root = OxmlElement("m:oMath")

    def emit(parent, row):
        for item in row:
            if isinstance(item, str):
                run = OxmlElement("m:r")
                text = OxmlElement("m:t")
                text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                text.text = item
                run.append(text)
                parent.append(run)
                continue
            kind, *args = item
            if kind in ("matrix2", "matrix3"):
                obj = OxmlElement("m:m")
                width = int(kind[-1])
                for index, arg in enumerate(args):
                    if not index % width:
                        line = OxmlElement("m:mr")
                        obj.append(line)
                    cell = OxmlElement("m:e")
                    emit(cell, arg)
                    line.append(cell)
                parent.append(obj)
                continue
            if kind in NARY_CHARS:
                obj = OxmlElement("m:nary")
                props = OxmlElement("m:naryPr")
                symbol = OxmlElement("m:chr")
                symbol.set(qn("m:val"), NARY_CHARS[kind])
                props.append(symbol)
                obj.append(props)
            elif kind in ("fSkw", "fLin"):
                obj = OxmlElement("m:f")
                props = OxmlElement("m:fPr")
                ftype = OxmlElement("m:type")
                ftype.set(qn("m:val"), "skw" if kind == "fSkw" else "lin")
                props.append(ftype)
                obj.append(props)
            elif kind in DELIM_PAIRS:
                beg, end = DELIM_PAIRS[kind]
                obj = OxmlElement("m:d")
                props = OxmlElement("m:dPr")
                bc = OxmlElement("m:begChr")
                bc.set(qn("m:val"), beg)
                ec = OxmlElement("m:endChr")
                ec.set(qn("m:val"), end)
                props.append(bc)
                props.append(ec)
                obj.append(props)
            elif kind in ACCENT_CHARS:
                obj = OxmlElement("m:acc")
                props = OxmlElement("m:accPr")
                ch = OxmlElement("m:chr")
                ch.set(qn("m:val"), ACCENT_CHARS[kind])
                props.append(ch)
                obj.append(props)
            elif kind in ("barTop", "barBot"):
                obj = OxmlElement("m:bar")
                props = OxmlElement("m:barPr")
                pos = OxmlElement("m:pos")
                pos.set(qn("m:val"), "top" if kind == "barTop" else "bot")
                props.append(pos)
                obj.append(props)
            else:
                obj = OxmlElement("m:" + kind)
            if kind == "rad" and not args[0]:
                props = OxmlElement("m:radPr")
                hide = OxmlElement("m:degHide")
                hide.set(qn("m:val"), "1")
                props.append(hide)
                obj.append(props)
            for name, children in zip(SLOTS[kind], args, strict=True):
                slot = OxmlElement("m:" + name)
                emit(slot, children)
                obj.append(slot)
            parent.append(obj)

    emit(root, decode(source))
    return root


def read_math(root):
    def parse(node, depth):
        if depth > 12:
            raise ValueError("公式嵌套过深")
        row = []
        for child in node:
            tag = child.tag
            if not isinstance(tag, str):
                continue
            kind = tag.split("}")[-1]
            if kind.endswith("Pr"):
                continue
            if tag == qn("m:r"):
                text = "".join(x.text or "" for x in child.findall(qn("m:t")))
                if text:
                    row.append(text)
            elif tag == qn("m:m"):
                lines = [r.findall(qn("m:e")) for r in child.findall(qn("m:mr"))]
                if len(lines) not in (2, 3) or any(
                    len(r) != len(lines) for r in lines
                ):
                    raise ValueError("不支持的矩阵大小")
                row.append(
                    [
                        f"matrix{len(lines)}",
                        *[parse(c, depth + 1) for r in lines for c in r],
                    ]
                )
            elif tag == qn("m:d"):
                beg_el = child.find(qn("m:dPr") + "/" + qn("m:begChr"))
                end_el = child.find(qn("m:dPr") + "/" + qn("m:endChr"))
                beg = beg_el.get(qn("m:val")) if beg_el is not None else "("
                end = end_el.get(qn("m:val")) if end_el is not None else ")"
                dkind = DELIM_BY_PAIR.get((beg, end), "dParen")
                e_els = child.findall(qn("m:e"))
                merged = []
                for idx, e_el in enumerate(e_els):
                    if idx:
                        merged.append(",")
                    merged.extend(parse(e_el, depth + 1))
                row.append([dkind, merged])
            elif tag == qn("m:acc"):
                ch_el = child.find(qn("m:accPr") + "/" + qn("m:chr"))
                ch = ch_el.get(qn("m:val")) if ch_el is not None else "̂"
                akind = ACCENT_BY_CHAR.get(ch, "accHat")
                e_el = child.find(qn("m:e"))
                row.append([akind, parse(e_el, depth + 1) if e_el is not None else []])
            elif tag == qn("m:bar"):
                pos_el = child.find(qn("m:barPr") + "/" + qn("m:pos"))
                pos = pos_el.get(qn("m:val")) if pos_el is not None else "top"
                bkind = "barBot" if pos == "bot" else "barTop"
                e_el = child.find(qn("m:e"))
                row.append([bkind, parse(e_el, depth + 1) if e_el is not None else []])
            elif tag == qn("m:nary"):
                char = child.find(qn("m:naryPr") + "/" + qn("m:chr"))
                symbol = char.get(qn("m:val")) if char is not None else "∫"
                nkind = NARY_BY_CHAR.get(symbol)
                if not nkind:
                    raise ValueError("不支持的运算符")
                args = [child.find(qn("m:" + s)) for s in SLOTS[nkind]]
                row.append(
                    [
                        nkind,
                        *[
                            parse(x, depth + 1) if x is not None else []
                            for x in args
                        ],
                    ]
                )
            elif tag == qn("m:f"):
                ft_el = child.find(qn("m:fPr") + "/" + qn("m:type"))
                ft = ft_el.get(qn("m:val")) if ft_el is not None else "bar"
                fkind = "fSkw" if ft == "skw" else "fLin" if ft == "lin" else "f"
                args = [child.find(qn("m:" + s)) for s in SLOTS[fkind]]
                row.append(
                    [
                        fkind,
                        *[
                            parse(x, depth + 1) if x is not None else []
                            for x in args
                        ],
                    ]
                )
            elif kind in (
                "rad",
                "sSup",
                "sSub",
                "sSubSup",
                "sPre",
                "func",
                "limLow",
                "limUpp",
            ) and tag == qn("m:" + kind):
                args = [child.find(qn("m:" + s)) for s in SLOTS[kind]]
                row.append(
                    [
                        kind,
                        *[
                            parse(x, depth + 1) if x is not None else []
                            for x in args
                        ],
                    ]
                )
            else:
                raise ValueError("不支持的公式结构")
        return row

    source = json.dumps(parse(root, 0), ensure_ascii=False, separators=(",", ":"))
    decode(source)
    if len(source) > 4096:
        raise ValueError("公式过长")
    return {"t": "\ufffc", "math": source}
