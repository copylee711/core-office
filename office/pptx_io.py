"""Native, security-hardened OOXML .pptx import and export (zero external deps beyond lxml)."""

from __future__ import annotations

import base64
import io
import json
import re
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from lxml import etree

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_CP = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

EMU_PER_PX = 9525  # 960px -> 9144000 EMU (10in), 540px -> 5143500 EMU (5.625in)
SLIDE_W_PX = 960
SLIDE_H_PX = 540

KIND_TO_PRST = {
    "rect": "rect",
    "dashed": "rect",
    "circle": "ellipse",
    "diamond": "diamond",
    "arrow": "rightArrow",
    "star": "star5",
    "callout": "wedgeRectCallout",
    "plus": "mathPlus",
    "minus": "mathMinus",
    "line": "line",
    "textbox": "rect",
}
PRST_TO_KIND = {
    "rect": "rect",
    "roundRect": "rect",
    "ellipse": "circle",
    "oval": "circle",
    "diamond": "diamond",
    "rightArrow": "arrow",
    "leftArrow": "arrow",
    "upArrow": "arrow",
    "downArrow": "arrow",
    "star5": "star",
    "wedgeRectCallout": "callout",
    "mathPlus": "plus",
    "mathMinus": "minus",
    "line": "line",
}

VALID_KINDS = {
    "rect",
    "circle",
    "arrow",
    "star",
    "diamond",
    "callout",
    "dashed",
    "line",
    "plus",
    "minus",
    "textbox",
    "image",
}


def _check_pptx(data: bytes) -> None:
    if not (0 < len(data) <= 10_000_000):
        raise ValueError("演示文稿大小超出限制")
    try:
        zf_ctx = ZipFile(io.BytesIO(data))
    except BadZipFile as exc:
        raise ValueError("文档不是有效的 PPTX 文件") from exc
    with zf_ctx as zf:
        infos = zf.infolist()
        if len(infos) >= 1500 or sum(i.file_size for i in infos) >= 48_000_000:
            raise ValueError("演示文稿内容超出限制")
        names = [i.filename for i in infos]
        if len(set(names)) != len(names) or "ppt/presentation.xml" not in names:
            raise ValueError("文档格式无效，缺少 ppt/presentation.xml")
        for info in infos:
            low = info.filename.lower()
            if (
                low.startswith("/")
                or ".." in low.split("/")
                or (info.flag_bits & 1)
                or "vbaproject" in low
                or "activex" in low
                or "embeddings/" in low
            ):
                raise ValueError("演示文稿包含不支持或受保护的组件")
            if low.endswith((".xml", ".rels")):
                raw = zf.read(info)
                if (
                    b"<!DOCTYPE" in raw.upper().replace(b"\x00", b"")
                    or b"macroenabled" in raw.lower()
                ):
                    raise ValueError("演示文稿包含不支持的 XML 声明或宏")


def _hex6(color: str, fallback: str = "446995") -> str:
    if color and re.fullmatch(r"#[0-9a-fA-F]{6}", color):
        return color[1:].upper()
    return fallback


def _add_text_body(
    parent: etree._Element,
    text: str,
    *,
    font_size_px: int = 18,
    color_hex: str = "1F2937",
    bold: bool = False,
    align: str = "l",
    anchor: str = "ctr",
) -> None:
    tx = etree.SubElement(parent, f"{{{NS_P}}}txBody")
    etree.SubElement(tx, f"{{{NS_A}}}bodyPr", wrap="square", anchor=anchor)
    etree.SubElement(tx, f"{{{NS_A}}}lstStyle")
    lines = text.split("\n") if text else [""]
    sz_val = str(max(800, min(7200, round(font_size_px * 75))))
    for line in lines:
        p_el = etree.SubElement(tx, f"{{{NS_A}}}p")
        etree.SubElement(p_el, f"{{{NS_A}}}pPr", algn=align)
        r_el = etree.SubElement(p_el, f"{{{NS_A}}}r")
        rpr = etree.SubElement(r_el, f"{{{NS_A}}}rPr", lang="zh-CN", sz=sz_val)
        if bold:
            rpr.set("b", "1")
        sf = etree.SubElement(rpr, f"{{{NS_A}}}solidFill")
        etree.SubElement(sf, f"{{{NS_A}}}srgbClr", val=color_hex)
        t_el = etree.SubElement(r_el, f"{{{NS_A}}}t")
        t_el.text = line


def _build_slide_xml(
    values: dict[str, str],
    slide_num: int,
    media_entries: list[tuple[str, bytes, str]],
) -> tuple[bytes, list[tuple[str, str, str]]]:
    """Build slide XML and return (xml_bytes, rels[(rid, rel_type, target)])."""
    nsmap = {"p": NS_P, "a": NS_A, "r": NS_R}
    sld = etree.Element(f"{{{NS_P}}}sld", nsmap=nsmap)
    if values.get(f"hidden:{slide_num}") == "1":
        sld.set("show", "0")
    csld = etree.SubElement(sld, f"{{{NS_P}}}cSld")

    bg = values.get(f"bg:{slide_num}", "")
    if re.fullmatch(r"#[0-9a-fA-F]{6}", bg):
        bg_el = etree.SubElement(csld, f"{{{NS_P}}}bg")
        bg_pr = etree.SubElement(bg_el, f"{{{NS_P}}}bgPr")
        sf = etree.SubElement(bg_pr, f"{{{NS_A}}}solidFill")
        etree.SubElement(sf, f"{{{NS_A}}}srgbClr", val=bg[1:].upper())
        etree.SubElement(bg_pr, f"{{{NS_A}}}effectLst")

    sp_tree = etree.SubElement(csld, f"{{{NS_P}}}spTree")
    nv_grp = etree.SubElement(sp_tree, f"{{{NS_P}}}nvGrpSpPr")
    etree.SubElement(nv_grp, f"{{{NS_P}}}cNvPr", id="1", name="")
    etree.SubElement(nv_grp, f"{{{NS_P}}}cNvGrpSpPr")
    etree.SubElement(nv_grp, f"{{{NS_P}}}nvPr")
    grp_pr = etree.SubElement(sp_tree, f"{{{NS_P}}}grpSpPr")
    g_xfrm = etree.SubElement(grp_pr, f"{{{NS_A}}}xfrm")
    etree.SubElement(g_xfrm, f"{{{NS_A}}}off", x="0", y="0")
    etree.SubElement(g_xfrm, f"{{{NS_A}}}ext", cx="0", cy="0")
    etree.SubElement(g_xfrm, f"{{{NS_A}}}chOff", x="0", y="0")
    etree.SubElement(g_xfrm, f"{{{NS_A}}}chExt", cx="0", cy="0")

    rels: list[tuple[str, str, str]] = [
        (
            "rId1",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
            "../slideLayouts/slideLayout1.xml",
        )
    ]
    next_id = 2

    def add_placeholder(
        name: str,
        ph_type: str,
        text: str,
        x: int,
        y: int,
        w: int,
        h: int,
        font_px: int,
        bold: bool = False,
        align: str = "l",
    ) -> None:
        nonlocal next_id
        if not text:
            return
        sp = etree.SubElement(sp_tree, f"{{{NS_P}}}sp")
        nv = etree.SubElement(sp, f"{{{NS_P}}}nvSpPr")
        etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=str(next_id), name=name)
        next_id += 1
        cnv = etree.SubElement(nv, f"{{{NS_P}}}cNvSpPr", txBox="1")
        etree.SubElement(cnv, f"{{{NS_A}}}spLocks", noGrp="1")
        nvpr = etree.SubElement(nv, f"{{{NS_P}}}nvPr")
        etree.SubElement(nvpr, f"{{{NS_P}}}ph", type=ph_type)
        sppr = etree.SubElement(sp, f"{{{NS_P}}}spPr")
        xfrm = etree.SubElement(sppr, f"{{{NS_A}}}xfrm")
        etree.SubElement(xfrm, f"{{{NS_A}}}off", x=str(x * EMU_PER_PX), y=str(y * EMU_PER_PX))
        etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=str(w * EMU_PER_PX), cy=str(h * EMU_PER_PX))
        geom = etree.SubElement(sppr, f"{{{NS_A}}}prstGeom", prst="rect")
        etree.SubElement(geom, f"{{{NS_A}}}avLst")
        etree.SubElement(sppr, f"{{{NS_A}}}noFill")
        _add_text_body(sp, text, font_size_px=font_px, bold=bold, align=align, anchor="t")

    layout = values.get(f"layout:{slide_num}", "title" if slide_num == 1 else "content")
    title = values.get(f"title:{slide_num}", "")
    subtitle = values.get(f"subtitle:{slide_num}", "")
    extra = values.get(f"extra:{slide_num}", "")

    if layout == "title":
        add_placeholder("CoreTitle", "ctrTitle", title, 80, 150, 800, 100, 36, bold=True, align="ctr")
        add_placeholder("CoreSubtitle", "subTitle", subtitle, 120, 270, 720, 90, 22, align="ctr")
    else:
        add_placeholder("CoreTitle", "title", title, 60, 40, 840, 72, 30, bold=True, align="l")
        if layout == "two":
            add_placeholder("CoreSubtitle", "body", subtitle, 60, 130, 405, 340, 18, align="l")
            add_placeholder("CoreExtra", "body", extra, 495, 130, 405, 340, 18, align="l")
        else:
            add_placeholder("CoreSubtitle", "body", subtitle, 60, 130, 840, 340, 18, align="l")
            if extra:
                add_placeholder("CoreExtra", "body", extra, 60, 360, 840, 120, 16, align="l")

    raw_shapes = values.get(f"shapes:{slide_num}", "")
    shapes: list[dict] = []
    if raw_shapes:
        try:
            parsed = json.loads(raw_shapes)
            if isinstance(parsed, list):
                shapes = parsed[:20]
        except ValueError:
            pass

    for item in shapes:
        kind = str(item.get("kind", "rect"))
        if kind not in VALID_KINDS:
            continue
        x = round(float(item.get("x", 100)))
        y = round(float(item.get("y", 100)))
        w = max(10, round(float(item.get("w", 150))))
        h = max(10, round(float(item.get("h", 90))))
        rot = round(float(item.get("rot", 0)))
        meta = {
            "id": str(item.get("id", f"s{next_id}")),
            "kind": kind,
            **({"locked": True} if item.get("locked") else {}),
            **({"groupId": str(item["groupId"])} if item.get("groupId") else {}),
        }
        descr = "core-shape:" + json.dumps(meta, separators=(",", ":"))

        if kind == "image" and isinstance(item.get("img"), str):
            m = re.fullmatch(r"data:image/(png|jpeg);base64,([a-zA-Z0-9+/]+=*)", item["img"])
            if not m:
                continue
            ext = "jpg" if m[1] == "jpeg" else "png"
            img_bytes = base64.b64decode(m[2])
            media_name = f"image{len(media_entries) + 1}.{ext}"
            media_entries.append((media_name, img_bytes, m[1]))
            rid = f"rId{len(rels) + 1}"
            rels.append(
                (
                    rid,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                    f"../media/{media_name}",
                )
            )
            pic = etree.SubElement(sp_tree, f"{{{NS_P}}}pic")
            nv = etree.SubElement(pic, f"{{{NS_P}}}nvPicPr")
            etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=str(next_id), name=f"CoreShape_{meta['id']}", descr=descr)
            next_id += 1
            cnv = etree.SubElement(nv, f"{{{NS_P}}}cNvPicPr")
            etree.SubElement(cnv, f"{{{NS_A}}}picLocks", noChangeAspect="1")
            etree.SubElement(nv, f"{{{NS_P}}}nvPr")
            bf = etree.SubElement(pic, f"{{{NS_P}}}blipFill")
            etree.SubElement(bf, f"{{{NS_A}}}blip", {f"{{{NS_R}}}embed": rid})
            st = etree.SubElement(bf, f"{{{NS_A}}}stretch")
            etree.SubElement(st, f"{{{NS_A}}}fillRect")
            sppr = etree.SubElement(pic, f"{{{NS_P}}}spPr")
            xfrm = etree.SubElement(sppr, f"{{{NS_A}}}xfrm")
            if rot:
                xfrm.set("rot", str(rot * 60000))
            etree.SubElement(xfrm, f"{{{NS_A}}}off", x=str(x * EMU_PER_PX), y=str(y * EMU_PER_PX))
            etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=str(w * EMU_PER_PX), cy=str(h * EMU_PER_PX))
            geom = etree.SubElement(sppr, f"{{{NS_A}}}prstGeom", prst="rect")
            etree.SubElement(geom, f"{{{NS_A}}}avLst")
            continue

        sp = etree.SubElement(sp_tree, f"{{{NS_P}}}sp")
        nv = etree.SubElement(sp, f"{{{NS_P}}}nvSpPr")
        etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=str(next_id), name=f"CoreShape_{meta['id']}", descr=descr)
        next_id += 1
        cnv = etree.SubElement(nv, f"{{{NS_P}}}cNvSpPr")
        if kind == "textbox":
            cnv.set("txBox", "1")
        if item.get("locked"):
            etree.SubElement(cnv, f"{{{NS_A}}}spLocks", noMove="1", noResize="1")
        etree.SubElement(nv, f"{{{NS_P}}}nvPr")

        sppr = etree.SubElement(sp, f"{{{NS_P}}}spPr")
        xfrm = etree.SubElement(sppr, f"{{{NS_A}}}xfrm")
        if rot:
            xfrm.set("rot", str(rot * 60000))
        etree.SubElement(xfrm, f"{{{NS_A}}}off", x=str(x * EMU_PER_PX), y=str(y * EMU_PER_PX))
        etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=str(w * EMU_PER_PX), cy=str(h * EMU_PER_PX))
        geom = etree.SubElement(sppr, f"{{{NS_A}}}prstGeom", prst=KIND_TO_PRST.get(kind, "rect"))
        etree.SubElement(geom, f"{{{NS_A}}}avLst")

        fill = str(item.get("fill", ""))
        if kind in ("dashed", "line"):
            etree.SubElement(sppr, f"{{{NS_A}}}noFill")
            ln = etree.SubElement(sppr, f"{{{NS_A}}}ln", w="25400")
            sf = etree.SubElement(ln, f"{{{NS_A}}}solidFill")
            etree.SubElement(sf, f"{{{NS_A}}}srgbClr", val=_hex6(fill))
            if kind == "dashed":
                etree.SubElement(ln, f"{{{NS_A}}}prstDash", val="dash")
        elif fill and re.fullmatch(r"#[0-9a-fA-F]{6}", fill):
            sf = etree.SubElement(sppr, f"{{{NS_A}}}solidFill")
            etree.SubElement(sf, f"{{{NS_A}}}srgbClr", val=fill[1:].upper())
        else:
            etree.SubElement(sppr, f"{{{NS_A}}}noFill")

        text = str(item.get("text", ""))
        color = _hex6(str(item.get("color", "#ffffff")), "1F2937" if kind == "textbox" else "FFFFFF")
        fsize = round(float(item.get("fontSize", 20 if kind == "textbox" else 16)))
        if text or kind == "textbox":
            _add_text_body(
                sp,
                text,
                font_size_px=fsize,
                color_hex=color,
                align="l" if kind == "textbox" else "ctr",
                anchor="t" if kind == "textbox" else "ctr",
            )

    # Slide transition
    tr = values.get(f"transition:{slide_num}", "")
    if tr in ("fade", "slide", "zoom"):
        tr_el = etree.SubElement(sld, f"{{{NS_P}}}transition")
        tag = {"fade": "fade", "slide": "push", "zoom": "zoom"}[tr]
        etree.SubElement(tr_el, f"{{{NS_P}}}{tag}")

    return etree.tostring(sld, encoding="UTF-8", xml_declaration=True), rels


def _build_notes_xml(notes_text: str) -> bytes:
    nsmap = {"p": NS_P, "a": NS_A, "r": NS_R}
    ns = etree.Element(f"{{{NS_P}}}notes", nsmap=nsmap)
    csld = etree.SubElement(ns, f"{{{NS_P}}}cSld")
    sp_tree = etree.SubElement(csld, f"{{{NS_P}}}spTree")
    nv_grp = etree.SubElement(sp_tree, f"{{{NS_P}}}nvGrpSpPr")
    etree.SubElement(nv_grp, f"{{{NS_P}}}cNvPr", id="1", name="")
    etree.SubElement(nv_grp, f"{{{NS_P}}}cNvGrpSpPr")
    etree.SubElement(nv_grp, f"{{{NS_P}}}nvPr")
    etree.SubElement(sp_tree, f"{{{NS_P}}}grpSpPr")

    sp = etree.SubElement(sp_tree, f"{{{NS_P}}}sp")
    nv = etree.SubElement(sp, f"{{{NS_P}}}nvSpPr")
    etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id="2", name="Notes Placeholder")
    etree.SubElement(nv, f"{{{NS_P}}}cNvSpPr")
    nvpr = etree.SubElement(nv, f"{{{NS_P}}}nvPr")
    etree.SubElement(nvpr, f"{{{NS_P}}}ph", type="body", idx="1")
    etree.SubElement(sp, f"{{{NS_P}}}spPr")
    _add_text_body(sp, notes_text, font_size_px=14, anchor="t")
    return etree.tostring(ns, encoding="UTF-8", xml_declaration=True)


def write_pptx(values: dict[str, str]) -> bytes:
    """Serialize Core Office pptx values dict into a valid .pptx PresentationML package."""
    total = max(1, min(100, int(values.get("slides") or "1")))
    order: list[int] = list(range(1, total + 1))
    if values.get("slideOrder"):
        try:
            parsed_order = json.loads(values["slideOrder"])
            if (
                isinstance(parsed_order, list)
                and parsed_order
                and all(isinstance(n, int) and 1 <= n <= total for n in parsed_order)
            ):
                order = parsed_order
        except ValueError:
            pass

    media_entries: list[tuple[str, bytes, str]] = []
    slide_files: list[tuple[int, bytes, list[tuple[str, str, str]], bytes | None]] = []

    for idx, slide_num in enumerate(order, 1):
        sld_xml, rels = _build_slide_xml(values, slide_num, media_entries)
        notes = values.get(f"notes:{slide_num}", "")
        notes_xml: bytes | None = None
        if notes:
            notes_xml = _build_notes_xml(notes)
            rels.append(
                (
                    f"rId{len(rels) + 1}",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
                    f"../notesSlides/notesSlide{idx}.xml",
                )
            )
        slide_files.append((idx, sld_xml, rels, notes_xml))

    # Build presentation.xml and its rels
    pres = etree.Element(
        f"{{{NS_P}}}presentation",
        nsmap={"p": NS_P, "a": NS_A, "r": NS_R},
    )
    mlst = etree.SubElement(pres, f"{{{NS_P}}}sldMasterIdLst")
    etree.SubElement(mlst, f"{{{NS_P}}}sldMasterId", {"id": "2147483648", f"{{{NS_R}}}id": "rId1"})
    slst = etree.SubElement(pres, f"{{{NS_P}}}sldIdLst")
    pres_rels = [
        (
            "rId1",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
            "slideMasters/slideMaster1.xml",
        )
    ]
    for i, (idx, _, _, _) in enumerate(slide_files):
        rid = f"rId{i + 2}"
        etree.SubElement(slst, f"{{{NS_P}}}sldId", {"id": str(256 + i), f"{{{NS_R}}}id": rid})
        pres_rels.append(
            (
                rid,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
                f"slides/slide{idx}.xml",
            )
        )
    etree.SubElement(
        pres,
        f"{{{NS_P}}}sldSz",
        cx=str(SLIDE_W_PX * EMU_PER_PX),
        cy=str(SLIDE_H_PX * EMU_PER_PX),
        type="screen16x9",
    )
    etree.SubElement(pres, f"{{{NS_P}}}notesSz", cx="6858000", cy="9144000")

    # Store Core Office deck metadata (theme, footer, per-slide layout/anim/grad bg) in docProps/custom.xml
    custom_meta = {
        "theme": values.get("theme", ""),
        "footer": values.get("footer", ""),
        "slides": [
            {
                "layout": values.get(f"layout:{n}", ""),
                "anim": values.get(f"anim:{n}", ""),
                "bg": values.get(f"bg:{n}", ""),
            }
            for n in order
        ],
    }
    custom_props = etree.Element(f"{{{NS_CP}}}Properties", nsmap={None: NS_CP, "vt": NS_VT})
    prop_el = etree.SubElement(
        custom_props,
        f"{{{NS_CP}}}property",
        fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
        pid="2",
        name="coreOfficeMeta",
    )
    lpw = etree.SubElement(prop_el, f"{{{NS_VT}}}lpwstr")
    lpw.text = json.dumps(custom_meta, ensure_ascii=False, separators=(",", ":"))

    # Content types
    ct = etree.Element(f"{{{NS_CT}}}Types", nsmap={None: NS_CT})
    etree.SubElement(ct, f"{{{NS_CT}}}Default", Extension="rels", ContentType="application/vnd.openxmlformats-package.relationships+xml")
    etree.SubElement(ct, f"{{{NS_CT}}}Default", Extension="xml", ContentType="application/xml")
    etree.SubElement(ct, f"{{{NS_CT}}}Default", Extension="png", ContentType="image/png")
    etree.SubElement(ct, f"{{{NS_CT}}}Default", Extension="jpg", ContentType="image/jpeg")
    etree.SubElement(
        ct,
        f"{{{NS_CT}}}Override",
        PartName="/ppt/presentation.xml",
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    )
    etree.SubElement(
        ct,
        f"{{{NS_CT}}}Override",
        PartName="/ppt/slideMasters/slideMaster1.xml",
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
    )
    etree.SubElement(
        ct,
        f"{{{NS_CT}}}Override",
        PartName="/ppt/slideLayouts/slideLayout1.xml",
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
    )
    etree.SubElement(
        ct,
        f"{{{NS_CT}}}Override",
        PartName="/ppt/theme/theme1.xml",
        ContentType="application/vnd.openxmlformats-officedocument.theme+xml",
    )
    etree.SubElement(
        ct,
        f"{{{NS_CT}}}Override",
        PartName="/docProps/custom.xml",
        ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml",
    )
    for idx, _, _, notes_xml in slide_files:
        etree.SubElement(
            ct,
            f"{{{NS_CT}}}Override",
            PartName=f"/ppt/slides/slide{idx}.xml",
            ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
        )
        if notes_xml is not None:
            etree.SubElement(
                ct,
                f"{{{NS_CT}}}Override",
                PartName=f"/ppt/notesSlides/notesSlide{idx}.xml",
                ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
            )

    def make_rels(items: list[tuple[str, str, str]]) -> bytes:
        root = etree.Element(f"{{{NS_PKG_REL}}}Relationships", nsmap={None: NS_PKG_REL})
        for rid, rtype, target in items:
            etree.SubElement(root, f"{{{NS_PKG_REL}}}Relationship", Id=rid, Type=rtype, Target=target)
        return etree.tostring(root, encoding="UTF-8", xml_declaration=True)

    root_rels = make_rels(
        [
            (
                "rId1",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "ppt/presentation.xml",
            ),
            (
                "rId2",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
                "docProps/custom.xml",
            ),
        ]
    )

    slide_master_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sldMaster xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
        f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f'<p:grpSpPr/></p:spTree></p:cSld>'
        f'<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        f'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        f'<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'
    ).encode()
    slide_layout_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sldLayout xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}" type="blank">'
        f'<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f'<p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>'
    ).encode()
    theme_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<a:theme xmlns:a="{NS_A}" name="CoreOffice"><a:themeElements>'
        f'<a:clrScheme name="CoreOffice">'
        f'<a:dk1><a:srgbClr val="1F2937"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        f'<a:dk2><a:srgbClr val="334155"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>'
        f'<a:accent1><a:srgbClr val="446995"/></a:accent1><a:accent2><a:srgbClr val="C43E1C"/></a:accent2>'
        f'<a:accent3><a:srgbClr val="107C41"/></a:accent3><a:accent4><a:srgbClr val="D97706"/></a:accent4>'
        f'<a:accent5><a:srgbClr val="7C3AED"/></a:accent5><a:accent6><a:srgbClr val="0891B2"/></a:accent6>'
        f'<a:hlink><a:srgbClr val="185ABD"/></a:hlink><a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>'
        f'</a:clrScheme>'
        f'<a:fontScheme name="CoreOffice"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
        f'<a:fmtScheme name="CoreOffice"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        f'<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        f'<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        f'<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
        f'</a:themeElements></a:theme>'
    ).encode()

    buf = io.BytesIO()
    with ZipFile(buf, "w", ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", etree.tostring(ct, encoding="UTF-8", xml_declaration=True))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("docProps/custom.xml", etree.tostring(custom_props, encoding="UTF-8", xml_declaration=True))
        zf.writestr("ppt/presentation.xml", etree.tostring(pres, encoding="UTF-8", xml_declaration=True))
        zf.writestr("ppt/_rels/presentation.xml.rels", make_rels(pres_rels))
        zf.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml)
        zf.writestr(
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            make_rels(
                [
                    (
                        "rId1",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
                        "../slideLayouts/slideLayout1.xml",
                    ),
                    (
                        "rId2",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
                        "../theme/theme1.xml",
                    ),
                ]
            ),
        )
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", slide_layout_xml)
        zf.writestr(
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            make_rels(
                [
                    (
                        "rId1",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
                        "../slideMasters/slideMaster1.xml",
                    )
                ]
            ),
        )
        zf.writestr("ppt/theme/theme1.xml", theme_xml)
        for media_name, img_bytes, _ in media_entries:
            zf.writestr(f"ppt/media/{media_name}", img_bytes)
        for idx, sld_xml, rels, notes_xml in slide_files:
            zf.writestr(f"ppt/slides/slide{idx}.xml", sld_xml)
            zf.writestr(f"ppt/slides/_rels/slide{idx}.xml.rels", make_rels(rels))
            if notes_xml is not None:
                zf.writestr(f"ppt/notesSlides/notesSlide{idx}.xml", notes_xml)
                zf.writestr(
                    f"ppt/notesSlides/_rels/notesSlide{idx}.xml.rels",
                    make_rels(
                        [
                            (
                                "rId1",
                                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
                                f"../slides/slide{idx}.xml",
                            )
                        ]
                    ),
                )
    return buf.getvalue()


def _resolve_rel_path(base_dir: str, target: str) -> str:
    parts = [p for p in (base_dir.split("/") if base_dir else []) + target.split("/") if p and p != "."]
    out: list[str] = []
    for p in parts:
        if p == "..":
            if out:
                out.pop()
        else:
            out.append(p)
    return "/".join(out)


def _extract_text(el: etree._Element) -> str:
    paras = el.findall(f".//{{{NS_A}}}p")
    lines = []
    for p in paras:
        txt = "".join(t.text or "" for t in p.findall(f".//{{{NS_A}}}t"))
        lines.append(txt)
    return "\n".join(lines).strip()


def read_pptx(data: bytes) -> tuple[dict[str, str], list[str]]:
    """Parse a .pptx package into Core Office pptx values dict + warnings."""
    _check_pptx(data)
    warnings: list[str] = []
    values: dict[str, str] = {}
    parser = etree.XMLParser(resolve_entities=False, no_network=True, dtd_validation=False)

    with ZipFile(io.BytesIO(data)) as zf:
        names = set(zf.namelist())

        def parse_xml(path: str) -> etree._Element | None:
            if path not in names:
                return None
            return etree.fromstring(zf.read(path), parser=parser)

        def read_rels(part_path: str) -> dict[str, tuple[str, str]]:
            if "/" in part_path:
                d, fname = part_path.rsplit("/", 1)
                rpath = f"{d}/_rels/{fname}.rels"
            else:
                d, rpath = "", f"_rels/{part_path}.rels"
            rel_el = parse_xml(rpath)
            out: dict[str, tuple[str, str]] = {}
            if rel_el is None:
                return out
            for rel in rel_el.findall(f"{{{NS_PKG_REL}}}Relationship"):
                rid = str(rel.get("Id") or "")
                rtype = str(rel.get("Type") or "")
                tgt = str(rel.get("Target") or "")
                if rid and tgt:
                    out[rid] = (rtype, _resolve_rel_path(d, tgt))
            return out

        pres_el = parse_xml("ppt/presentation.xml")
        if pres_el is None:
            raise ValueError("文档格式无效，无法读取演示文稿")
        pres_rels = read_rels("ppt/presentation.xml")

        sld_sz = pres_el.find(f"{{{NS_P}}}sldSz")
        cx_total = int(sld_sz.get("cx", str(SLIDE_W_PX * EMU_PER_PX))) if sld_sz is not None else SLIDE_W_PX * EMU_PER_PX
        cy_total = int(sld_sz.get("cy", str(SLIDE_H_PX * EMU_PER_PX))) if sld_sz is not None else SLIDE_H_PX * EMU_PER_PX
        scale_x = SLIDE_W_PX / max(1, cx_total)
        scale_y = SLIDE_H_PX / max(1, cy_total)

        slide_paths: list[str] = []
        sld_id_lst = pres_el.find(f"{{{NS_P}}}sldIdLst")
        if sld_id_lst is not None:
            for sid in sld_id_lst.findall(f"{{{NS_P}}}sldId"):
                rid = str(sid.get(f"{{{NS_R}}}id") or "")
                if rid in pres_rels:
                    slide_paths.append(pres_rels[rid][1])
        if not slide_paths:
            slide_paths = sorted(n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        if not slide_paths:
            raise ValueError("演示文稿不包含任何幻灯片")
        if len(slide_paths) > 100:
            warnings.append("幻灯片超过 100 页，已截取前 100 页")
            slide_paths = slide_paths[:100]

        # Read optional custom metadata
        custom_meta: dict = {}
        custom_el = parse_xml("docProps/custom.xml")
        if custom_el is not None:
            for prop in custom_el.findall(f"{{{NS_CP}}}property"):
                if prop.get("name") == "coreOfficeMeta":
                    lpw = prop.find(f"{{{NS_VT}}}lpwstr")
                    if lpw is not None and lpw.text:
                        try:
                            custom_meta = json.loads(lpw.text)
                        except ValueError:
                            pass

        if custom_meta.get("theme") in ("light", "blue", "dark", "warm", "green"):
            values["theme"] = str(custom_meta["theme"])
        if isinstance(custom_meta.get("footer"), str) and custom_meta["footer"]:
            values["footer"] = custom_meta["footer"]

        values["slides"] = str(len(slide_paths))
        values["slideOrder"] = json.dumps(list(range(1, len(slide_paths) + 1)))

        meta_slides = custom_meta.get("slides") if isinstance(custom_meta.get("slides"), list) else []

        for idx, spath in enumerate(slide_paths, 1):
            sld_el = parse_xml(spath)
            if sld_el is None:
                continue
            srels = read_rels(spath)

            if sld_el.get("show") == "0":
                values[f"hidden:{idx}"] = "1"

            # Slide background
            bg_clr = sld_el.find(f".//{{{NS_P}}}bg//{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
            if bg_clr is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", str(bg_clr.get("val") or "")):
                values[f"bg:{idx}"] = "#" + str(bg_clr.get("val")).lower()

            # Apply custom slide metadata (layout/anim/gradient bg)
            if idx - 1 < len(meta_slides) and isinstance(meta_slides[idx - 1], dict):
                ms = meta_slides[idx - 1]
                if ms.get("layout") in ("title", "content", "two", "blank"):
                    values[f"layout:{idx}"] = str(ms["layout"])
                if ms.get("anim") in ("none", "fadeIn", "riseUp", "zoomIn"):
                    values[f"anim:{idx}"] = str(ms["anim"])
                if ms.get("bg") and re.fullmatch(r"#[0-9a-fA-F]{6}|grad[1-4]", str(ms["bg"])):
                    values[f"bg:{idx}"] = str(ms["bg"])

            # Transition
            tr_el = sld_el.find(f"{{{NS_P}}}transition")
            if tr_el is not None:
                if tr_el.find(f"{{{NS_P}}}fade") is not None:
                    values[f"transition:{idx}"] = "fade"
                elif tr_el.find(f"{{{NS_P}}}push") is not None or tr_el.find(f"{{{NS_P}}}wipe") is not None:
                    values[f"transition:{idx}"] = "slide"
                elif tr_el.find(f"{{{NS_P}}}zoom") is not None:
                    values[f"transition:{idx}"] = "zoom"

            # Notes slide
            for (rtype, target_path) in srels.values():
                if rtype.endswith("/notesSlide"):
                    notes_el = parse_xml(target_path)
                    if notes_el is not None:
                        for nsp in notes_el.findall(f".//{{{NS_P}}}sp"):
                            ph = nsp.find(f".//{{{NS_P}}}ph")
                            if ph is not None and ph.get("type") == "body":
                                ntxt = _extract_text(nsp)
                                if ntxt:
                                    values[f"notes:{idx}"] = ntxt[:4000]
                                break

            sp_tree = sld_el.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")
            if sp_tree is None:
                continue

            shapes_out: list[dict] = []
            title_val = ""
            sub_val = ""
            extra_val = ""

            for child in sp_tree:
                tag = etree.QName(child).localname
                if tag == "sp":
                    cnv_pr = child.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvPr")
                    sp_name = str(cnv_pr.get("name") or "") if cnv_pr is not None else ""
                    descr = str(cnv_pr.get("descr") or "") if cnv_pr is not None else ""
                    ph = child.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                    ph_type = str(ph.get("type") or "") if ph is not None else ""
                    txt = _extract_text(child)

                    # Placeholders -> title/subtitle/extra
                    if sp_name == "CoreTitle" or (ph is not None and ph_type in ("title", "ctrTitle") and not title_val):
                        title_val = txt[:4000]
                        continue
                    if sp_name == "CoreSubtitle" or (ph is not None and ph_type in ("subTitle", "body") and not sub_val):
                        sub_val = txt[:4000]
                        continue
                    if sp_name == "CoreExtra" or (ph is not None and ph_type == "body" and not extra_val):
                        extra_val = txt[:4000]
                        continue

                    if len(shapes_out) >= 20:
                        continue

                    # Parse geometry
                    xfrm = child.find(f"{{{NS_P}}}spPr/{{{NS_A}}}xfrm")
                    off = xfrm.find(f"{{{NS_A}}}off") if xfrm is not None else None
                    ext = xfrm.find(f"{{{NS_A}}}ext") if xfrm is not None else None
                    x = max(0, min(1200, round(int(off.get("x", "0")) * scale_x))) if off is not None else 100
                    y = max(0, min(1200, round(int(off.get("y", "0")) * scale_y))) if off is not None else 100
                    w = max(20, min(1200, round(int(ext.get("cx", str(150 * EMU_PER_PX))) * scale_x))) if ext is not None else 150
                    h = max(20, min(1200, round(int(ext.get("cy", str(90 * EMU_PER_PX))) * scale_y))) if ext is not None else 90
                    rot = 0
                    if xfrm is not None and xfrm.get("rot"):
                        rot = round(int(xfrm.get("rot")) / 60000) % 360

                    meta: dict = {}
                    if descr.startswith("core-shape:"):
                        try:
                            meta = json.loads(descr[len("core-shape:") :])
                        except ValueError:
                            meta = {}

                    prst_el = child.find(f"{{{NS_P}}}spPr/{{{NS_A}}}prstGeom")
                    prst = str(prst_el.get("prst") or "rect") if prst_el is not None else "rect"
                    cnv_sp = child.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvSpPr")
                    is_txbox = cnv_sp is not None and cnv_sp.get("txBox") == "1"

                    kind = str(meta.get("kind") or ("textbox" if is_txbox else PRST_TO_KIND.get(prst, "rect")))
                    if kind not in VALID_KINDS or kind == "image":
                        kind = "rect"

                    fill = ""
                    sf_clr = child.find(f"{{{NS_P}}}spPr/{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
                    if sf_clr is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", str(sf_clr.get("val") or "")):
                        fill = "#" + str(sf_clr.get("val")).lower()
                    elif kind in ("dashed", "line"):
                        ln_clr = child.find(f"{{{NS_P}}}spPr/{{{NS_A}}}ln/{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
                        if ln_clr is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", str(ln_clr.get("val") or "")):
                            fill = "#" + str(ln_clr.get("val")).lower()
                        else:
                            fill = "#446995"
                    elif kind != "textbox":
                        fill = "#446995"

                    rpr = child.find(f".//{{{NS_A}}}rPr")
                    t_color = "#1f2937" if kind == "textbox" else "#ffffff"
                    fsize = 20 if kind == "textbox" else 16
                    if rpr is not None:
                        tc = rpr.find(f"{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
                        if tc is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", str(tc.get("val") or "")):
                            t_color = "#" + str(tc.get("val")).lower()
                        if rpr.get("sz") and str(rpr.get("sz")).isdigit():
                            fsize = max(8, min(72, round(int(rpr.get("sz")) / 75)))

                    sid_str = str(meta.get("id") or f"s{idx}_{len(shapes_out) + 1}")
                    if not re.fullmatch(r"[\w-]{1,32}", sid_str):
                        sid_str = f"s{idx}_{len(shapes_out) + 1}"

                    sp_locks = child.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvSpPr/{{{NS_A}}}spLocks")
                    locked = bool(meta.get("locked")) or (
                        sp_locks is not None and sp_locks.get("noMove") == "1"
                    )

                    sh: dict = {
                        "id": sid_str,
                        "kind": kind,
                        "x": x,
                        "y": y,
                        "w": w,
                        "h": h,
                        "fill": fill,
                        "color": t_color,
                        "fontSize": fsize,
                        "text": txt[:500],
                    }
                    if rot:
                        sh["rot"] = rot
                    if locked:
                        sh["locked"] = True
                    if isinstance(meta.get("groupId"), str) and re.fullmatch(r"[\w-]{1,32}", meta["groupId"]):
                        sh["groupId"] = meta["groupId"]
                    shapes_out.append(sh)

                elif tag == "pic" and len(shapes_out) < 20:
                    cnv_pr = child.find(f"{{{NS_P}}}nvPicPr/{{{NS_P}}}cNvPr")
                    descr = str(cnv_pr.get("descr") or "") if cnv_pr is not None else ""
                    meta = {}
                    if descr.startswith("core-shape:"):
                        try:
                            meta = json.loads(descr[len("core-shape:") :])
                        except ValueError:
                            meta = {}
                    blip = child.find(f".//{{{NS_A}}}blip")
                    rid = str(blip.get(f"{{{NS_R}}}embed") or "") if blip is not None else ""
                    if rid not in srels:
                        continue
                    mpath = srels[rid][1]
                    if mpath not in names:
                        continue
                    raw_img = zf.read(mpath)
                    if len(raw_img) > 220000:
                        warnings.append(f"第 {idx} 页图片超过 220 KB，已跳过")
                        continue
                    low_m = mpath.lower()
                    if low_m.endswith(".png"):
                        mime = "png"
                    elif low_m.endswith((".jpg", ".jpeg")):
                        mime = "jpeg"
                    else:
                        continue
                    data_uri = f"data:image/{mime};base64," + base64.b64encode(raw_img).decode("ascii")
                    xfrm = child.find(f"{{{NS_P}}}spPr/{{{NS_A}}}xfrm")
                    off = xfrm.find(f"{{{NS_A}}}off") if xfrm is not None else None
                    ext = xfrm.find(f"{{{NS_A}}}ext") if xfrm is not None else None
                    x = max(0, min(1200, round(int(off.get("x", "0")) * scale_x))) if off is not None else 120
                    y = max(0, min(1200, round(int(off.get("y", "0")) * scale_y))) if off is not None else 120
                    w = max(20, min(1200, round(int(ext.get("cx", str(280 * EMU_PER_PX))) * scale_x))) if ext is not None else 280
                    h = max(20, min(1200, round(int(ext.get("cy", str(180 * EMU_PER_PX))) * scale_y))) if ext is not None else 180
                    sid_str = str(meta.get("id") or f"img{idx}_{len(shapes_out) + 1}")
                    if not re.fullmatch(r"[\w-]{1,32}", sid_str):
                        sid_str = f"img{idx}_{len(shapes_out) + 1}"
                    sh = {
                        "id": sid_str,
                        "kind": "image",
                        "x": x,
                        "y": y,
                        "w": w,
                        "h": h,
                        "fill": "",
                        "color": "#ffffff",
                        "fontSize": 16,
                        "text": "",
                        "img": data_uri,
                    }
                    if meta.get("locked"):
                        sh["locked"] = True
                    shapes_out.append(sh)

            if title_val:
                values[f"title:{idx}"] = title_val
            if sub_val:
                values[f"subtitle:{idx}"] = sub_val
            if extra_val:
                values[f"extra:{idx}"] = extra_val
            if shapes_out:
                values[f"shapes:{idx}"] = json.dumps(shapes_out, ensure_ascii=False, separators=(",", ":"))

    return values, warnings
