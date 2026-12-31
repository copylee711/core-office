"""Native, security-hardened OOXML .xlsx import and export (zero external deps beyond lxml)."""

from __future__ import annotations

import io
import json
import re
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from lxml import etree

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

COLS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"

NUMFMT_TO_CODE = {
    "general": (0, "General"),
    "fixed0": (1, "0"),
    "fixed2": (2, "0.00"),
    "comma": (3, "#,##0"),
    "percent": (10, "0.00%"),
    "currency": (164, "¥#,##0.00"),
    "fixed1": (165, "0.0"),
    "fixed3": (166, "0.000"),
}
CODE_TO_NUMFMT = {
    0: "general",
    1: "fixed0",
    2: "fixed2",
    3: "comma",
    4: "comma",
    9: "percent",
    10: "percent",
    164: "currency",
    165: "fixed1",
    166: "fixed3",
}


def _col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        if "A" <= ch <= "Z":
            n = n * 26 + (ord(ch) - 64)
    return n - 1


def _parse_cell_ref(ref: str) -> tuple[int, int] | None:
    m = re.fullmatch(r"([A-Z]{1,3})([1-9]\d{0,5})", ref.upper())
    if not m:
        return None
    return _col_to_idx(m[1]), int(m[2])


def _sheet_prefix(sid: str) -> str:
    return "" if sid == "s1" else f"{sid}!"


def _check_xlsx(data: bytes) -> None:
    if not (0 < len(data) <= 6_000_000):
        raise ValueError("文档大小超出限制")
    try:
        zf_ctx = ZipFile(io.BytesIO(data))
    except BadZipFile as exc:
        raise ValueError("文档不是有效的 XLSX 文件") from exc
    with zf_ctx as zf:
        infos = zf.infolist()
        if len(infos) >= 1500 or sum(i.file_size for i in infos) >= 32_000_000:
            raise ValueError("文档内容超出限制")
        names = [i.filename for i in infos]
        if len(set(names)) != len(names) or "xl/workbook.xml" not in names:
            raise ValueError("文档格式无效，缺少 xl/workbook.xml")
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
                raise ValueError("文档包含不支持或受保护的组件")
            if low.endswith((".xml", ".rels")):
                raw = zf.read(info)
                if (
                    b"<!DOCTYPE" in raw.upper().replace(b"\x00", b"")
                    or b"macroenabled" in raw.lower()
                ):
                    raise ValueError("文档包含不支持的 XML 声明或宏")


def write_xlsx(values: dict[str, str]) -> bytes:
    """Serialize Core Office xlsx values dict into a valid .xlsx package."""
    sheets = [{"id": "s1", "name": "Sheet1"}]
    if values.get("sheets"):
        try:
            parsed = json.loads(values["sheets"])
            if isinstance(parsed, list) and parsed:
                sheets = parsed[:12]
        except ValueError:
            pass

    # Build style table dynamically: fonts, fills, borders, xfs.
    fonts: list[tuple[str, str, str, str, str]] = [("", "", "", "", "")]  # (name, size, color, bold, italic)
    font_map = {fonts[0]: 0}
    fills: list[str] = ["none", "gray125"]
    fill_map = {"": 0}
    borders: list[str] = [""]
    border_map = {"": 0}
    xfs: list[tuple[int, int, int, int, str, str, str]] = [
        (0, 0, 0, 0, "", "", "")
    ]  # (numFmtId, fontId, fillId, borderId, align, valign, wrap)
    xf_map = {xfs[0]: 0}

    def get_xf(cell_key: str) -> int:
        font_key = (
            values.get(cell_key + "@font", ""),
            values.get(cell_key + "@size", ""),
            values.get(cell_key + "@color", ""),
            values.get(cell_key + "@bold", ""),
            values.get(cell_key + "@italic", ""),
        )
        if font_key not in font_map:
            font_map[font_key] = len(fonts)
            fonts.append(font_key)
        f_hex = values.get(cell_key + "@fill", "")
        if f_hex not in fill_map:
            fill_map[f_hex] = len(fills)
            fills.append(f_hex)
        b_flag = values.get(cell_key + "@border", "")
        if b_flag not in border_map:
            border_map[b_flag] = len(borders)
            borders.append(b_flag)
        nf_name = values.get(cell_key + "@numfmt", "general")
        nf_id = NUMFMT_TO_CODE.get(nf_name, (0, "General"))[0]
        xf_key = (
            nf_id,
            font_map[font_key],
            fill_map[f_hex],
            border_map[b_flag],
            values.get(cell_key + "@align", ""),
            values.get(cell_key + "@valign", ""),
            values.get(cell_key + "@wrap", ""),
        )
        if xf_key not in xf_map:
            xf_map[xf_key] = len(xfs)
            xfs.append(xf_key)
        return xf_map[xf_key]

    sheet_xmls: list[bytes] = []
    for sh in sheets:
        sid = sh["id"]
        pref = _sheet_prefix(sid)
        ws = etree.Element(f"{{{NS_MAIN}}}worksheet", nsmap={None: NS_MAIN})

        # Sheet view + freeze panes (X01)
        freeze_raw = values.get(pref + "freeze", "")
        if freeze_raw and re.fullmatch(r"\d{1,2},\d{1,2}", freeze_raw):
            fr, fc = map(int, freeze_raw.split(","))
            if fr > 0 or fc > 0:
                svs = etree.SubElement(ws, f"{{{NS_MAIN}}}sheetViews")
                sv = etree.SubElement(svs, f"{{{NS_MAIN}}}sheetView", workbookViewId="0")
                pane = etree.SubElement(sv, f"{{{NS_MAIN}}}pane", state="frozen")
                if fc > 0:
                    pane.set("xSplit", str(fc))
                if fr > 0:
                    pane.set("ySplit", str(fr))
                top_left = f"{COLS[min(25, fc)]}{min(100, fr + 1)}"
                pane.set("topLeftCell", top_left)
                pane.set(
                    "activePane",
                    "bottomRight"
                    if (fr > 0 and fc > 0)
                    else ("bottomLeft" if fr > 0 else "topRight"),
                )

        # Column widths
        col_els = []
        for ci, col_let in enumerate(COLS, 1):
            cw = values.get(pref + f"colW:{col_let}", "")
            if cw.isdigit():
                col_els.append((ci, max(4.0, round(int(cw) / 7.5, 2))))
        if col_els:
            cols_node = etree.SubElement(ws, f"{{{NS_MAIN}}}cols")
            for ci, width_ch in col_els:
                etree.SubElement(
                    cols_node,
                    f"{{{NS_MAIN}}}col",
                    min=str(ci),
                    max=str(ci),
                    width=str(width_ch),
                    customWidth="1",
                )

        # Collect populated cells & styled cells
        row_cells: dict[int, list[tuple[int, str, str, int]]] = {}
        merges: list[str] = []
        for r in range(1, 101):
            for ci, col_let in enumerate(COLS):
                bare = f"{col_let}{r}"
                full = pref + bare
                raw_val = values.get(full, "")
                xf_idx = get_xf(full)
                span_val = values.get(full + "@span", "")
                if span_val and re.fullmatch(r"[1-9]\d?x[1-9]\d?", span_val):
                    sc, sr = map(int, span_val.split("x"))
                    if sc > 1 or sr > 1:
                        end_c = COLS[min(25, ci + sc - 1)]
                        end_r = min(100, r + sr - 1)
                        merges.append(f"{bare}:{end_c}{end_r}")
                if raw_val != "" or xf_idx != 0:
                    row_cells.setdefault(r, []).append((ci, bare, raw_val, xf_idx))

        sd = etree.SubElement(ws, f"{{{NS_MAIN}}}sheetData")
        for r in sorted(row_cells):
            row_el = etree.SubElement(sd, f"{{{NS_MAIN}}}row", r=str(r))
            rh = values.get(pref + f"rowH:{r}", "")
            if rh.isdigit():
                row_el.set("ht", str(round(int(rh) * 0.75, 2)))
                row_el.set("customHeight", "1")
            for _, bare, raw_val, xf_idx in row_cells[r]:
                c_el = etree.SubElement(row_el, f"{{{NS_MAIN}}}c", r=bare)
                if xf_idx:
                    c_el.set("s", str(xf_idx))
                if raw_val.startswith("=") and len(raw_val) > 1:
                    f_el = etree.SubElement(c_el, f"{{{NS_MAIN}}}f")
                    f_el.text = raw_val[1:]
                elif raw_val != "":
                    try:
                        num = float(raw_val)
                        if raw_val.strip() == raw_val and not re.match(r"^0\d+", raw_val):
                            v_el = etree.SubElement(c_el, f"{{{NS_MAIN}}}v")
                            v_el.text = str(int(num)) if num.is_integer() and "." not in raw_val else raw_val
                            continue
                    except ValueError:
                        pass
                    c_el.set("t", "inlineStr")
                    is_el = etree.SubElement(c_el, f"{{{NS_MAIN}}}is")
                    t_el = etree.SubElement(is_el, f"{{{NS_MAIN}}}t")
                    if raw_val != raw_val.strip():
                        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    t_el.text = raw_val

        if merges:
            mc = etree.SubElement(ws, f"{{{NS_MAIN}}}mergeCells", count=str(len(merges)))
            for mref in merges:
                etree.SubElement(mc, f"{{{NS_MAIN}}}mergeCell", ref=mref)

        sheet_xmls.append(etree.tostring(ws, encoding="UTF-8", xml_declaration=True))

    # Build styles.xml
    ss = etree.Element(f"{{{NS_MAIN}}}styleSheet", nsmap={None: NS_MAIN})
    nfs = etree.SubElement(ss, f"{{{NS_MAIN}}}numFmts", count="3")
    for nfid, code in ((164, "¥#,##0.00"), (165, "0.0"), (166, "0.000")):
        etree.SubElement(nfs, f"{{{NS_MAIN}}}numFmt", numFmtId=str(nfid), formatCode=code)
    fonts_el = etree.SubElement(ss, f"{{{NS_MAIN}}}fonts", count=str(len(fonts)))
    for fname, fsize, fcolor, fbold, fitalic in fonts:
        fe = etree.SubElement(fonts_el, f"{{{NS_MAIN}}}font")
        if fbold == "1":
            etree.SubElement(fe, f"{{{NS_MAIN}}}b")
        if fitalic == "1":
            etree.SubElement(fe, f"{{{NS_MAIN}}}i")
        etree.SubElement(fe, f"{{{NS_MAIN}}}sz", val=fsize or "11")
        if fcolor and re.fullmatch(r"#[0-9a-fA-F]{6}", fcolor):
            etree.SubElement(fe, f"{{{NS_MAIN}}}color", rgb="FF" + fcolor[1:].upper())
        etree.SubElement(fe, f"{{{NS_MAIN}}}name", val=fname or "Calibri")
    fills_el = etree.SubElement(ss, f"{{{NS_MAIN}}}fills", count=str(len(fills)))
    for fval in fills:
        fl = etree.SubElement(fills_el, f"{{{NS_MAIN}}}fill")
        if fval in ("none", "gray125"):
            etree.SubElement(fl, f"{{{NS_MAIN}}}patternFill", patternType=fval)
        elif re.fullmatch(r"#[0-9a-fA-F]{6}", fval):
            pf = etree.SubElement(fl, f"{{{NS_MAIN}}}patternFill", patternType="solid")
            etree.SubElement(pf, f"{{{NS_MAIN}}}fgColor", rgb="FF" + fval[1:].upper())
    borders_el = etree.SubElement(ss, f"{{{NS_MAIN}}}borders", count=str(len(borders)))
    for bval in borders:
        bd = etree.SubElement(borders_el, f"{{{NS_MAIN}}}border")
        for side in ("left", "right", "top", "bottom"):
            se = etree.SubElement(bd, f"{{{NS_MAIN}}}{side}")
            if bval == "1":
                se.set("style", "thin")
                etree.SubElement(se, f"{{{NS_MAIN}}}color", rgb="FF888888")
        etree.SubElement(bd, f"{{{NS_MAIN}}}diagonal")
    xfs_el = etree.SubElement(ss, f"{{{NS_MAIN}}}cellXfs", count=str(len(xfs)))
    for nfid, fid, flid, bid, al, val, wr in xfs:
        xe = etree.SubElement(
            xfs_el,
            f"{{{NS_MAIN}}}xf",
            numFmtId=str(nfid),
            fontId=str(fid),
            fillId=str(flid),
            borderId=str(bid),
        )
        if nfid:
            xe.set("applyNumberFormat", "1")
        if fid:
            xe.set("applyFont", "1")
        if flid:
            xe.set("applyFill", "1")
        if bid:
            xe.set("applyBorder", "1")
        if al or val or wr == "1":
            xe.set("applyAlignment", "1")
            al_el = etree.SubElement(xe, f"{{{NS_MAIN}}}alignment")
            if al:
                al_el.set("horizontal", al)
            if val:
                al_el.set("vertical", "center" if val == "middle" else val)
            if wr == "1":
                al_el.set("wrapText", "1")

    # workbook.xml + rels + content types
    wb = etree.Element(
        f"{{{NS_MAIN}}}workbook", nsmap={None: NS_MAIN, "r": NS_REL}
    )
    shs = etree.SubElement(wb, f"{{{NS_MAIN}}}sheets")
    wb_rels = etree.Element(f"{{{NS_PKG_REL}}}Relationships", nsmap={None: NS_PKG_REL})
    ct = etree.Element(f"{{{NS_CT}}}Types", nsmap={None: NS_CT})
    etree.SubElement(
        ct, f"{{{NS_CT}}}Default", Extension="rels", ContentType="application/vnd.openxmlformats-package.relationships+xml"
    )
    etree.SubElement(ct, f"{{{NS_CT}}}Default", Extension="xml", ContentType="application/xml")
    etree.SubElement(
        ct,
        f"{{{NS_CT}}}Override",
        PartName="/xl/workbook.xml",
        ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    )
    etree.SubElement(
        ct,
        f"{{{NS_CT}}}Override",
        PartName="/xl/styles.xml",
        ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
    )
    for idx, sh in enumerate(sheets, 1):
        rid = f"rId{idx}"
        etree.SubElement(
            shs,
            f"{{{NS_MAIN}}}sheet",
            name=(sh.get("name") or f"Sheet{idx}")[:30],
            sheetId=str(idx),
            **{f"{{{NS_REL}}}id": rid},
        )
        etree.SubElement(
            wb_rels,
            f"{{{NS_PKG_REL}}}Relationship",
            Id=rid,
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            Target=f"worksheets/sheet{idx}.xml",
        )
        etree.SubElement(
            ct,
            f"{{{NS_CT}}}Override",
            PartName=f"/xl/worksheets/sheet{idx}.xml",
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        )
    etree.SubElement(
        wb_rels,
        f"{{{NS_PKG_REL}}}Relationship",
        Id=f"rId{len(sheets) + 1}",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        Target="styles.xml",
    )
    root_rels = etree.Element(f"{{{NS_PKG_REL}}}Relationships", nsmap={None: NS_PKG_REL})
    etree.SubElement(
        root_rels,
        f"{{{NS_PKG_REL}}}Relationship",
        Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        Target="xl/workbook.xml",
    )

    out = io.BytesIO()
    with ZipFile(out, "w", ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", etree.tostring(ct, encoding="UTF-8", xml_declaration=True))
        zf.writestr("_rels/.rels", etree.tostring(root_rels, encoding="UTF-8", xml_declaration=True))
        zf.writestr("xl/workbook.xml", etree.tostring(wb, encoding="UTF-8", xml_declaration=True))
        zf.writestr("xl/_rels/workbook.xml.rels", etree.tostring(wb_rels, encoding="UTF-8", xml_declaration=True))
        zf.writestr("xl/styles.xml", etree.tostring(ss, encoding="UTF-8", xml_declaration=True))
        for idx, xml_bytes in enumerate(sheet_xmls, 1):
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", xml_bytes)
    return out.getvalue()


def read_xlsx(data: bytes) -> tuple[dict[str, str], list[str]]:
    """Parse an .xlsx file into Core Office xlsx values dict and warning list."""
    _check_xlsx(data)
    warnings: set[str] = set()
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    values: dict[str, str] = {}
    with ZipFile(io.BytesIO(data)) as zf:
        names = set(zf.namelist())
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names:
            sst = etree.fromstring(zf.read("xl/sharedStrings.xml"), parser)
            for si in sst.findall(f"{{{NS_MAIN}}}si"):
                shared_strings.append("".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t")))

        # Parse styles.xml if present
        xf_styles: list[dict[str, str]] = []
        if "xl/styles.xml" in names:
            st_root = etree.fromstring(zf.read("xl/styles.xml"), parser)
            font_list: list[dict[str, str]] = []
            for fe in st_root.findall(f"{{{NS_MAIN}}}fonts/{{{NS_MAIN}}}font"):
                fd: dict[str, str] = {}
                if fe.find(f"{{{NS_MAIN}}}b") is not None:
                    fd["bold"] = "1"
                if fe.find(f"{{{NS_MAIN}}}i") is not None:
                    fd["italic"] = "1"
                cl = fe.find(f"{{{NS_MAIN}}}color")
                if cl is not None:
                    rgb = cl.get("rgb", "")
                    if re.fullmatch(r"[0-9a-fA-F]{8}", rgb):
                        fd["color"] = "#" + rgb[2:].lower()
                font_list.append(fd)
            fill_list: list[str] = []
            for fl in st_root.findall(f"{{{NS_MAIN}}}fills/{{{NS_MAIN}}}fill"):
                pf = fl.find(f"{{{NS_MAIN}}}patternFill")
                fg = pf.find(f"{{{NS_MAIN}}}fgColor") if pf is not None else None
                rgb = fg.get("rgb", "") if fg is not None else ""
                fill_list.append("#" + rgb[2:].lower() if re.fullmatch(r"[0-9a-fA-F]{8}", rgb) else "")
            border_list: list[str] = []
            for bd in st_root.findall(f"{{{NS_MAIN}}}borders/{{{NS_MAIN}}}border"):
                has_b = any(
                    bd.find(f"{{{NS_MAIN}}}{s}") is not None
                    and bd.find(f"{{{NS_MAIN}}}{s}").get("style")
                    for s in ("left", "right", "top", "bottom")
                )
                border_list.append("1" if has_b else "")
            for xe in st_root.findall(f"{{{NS_MAIN}}}cellXfs/{{{NS_MAIN}}}xf"):
                sd_map: dict[str, str] = {}
                fid = int(xe.get("fontId", "0") or "0")
                if 0 <= fid < len(font_list):
                    sd_map.update(font_list[fid])
                flid = int(xe.get("fillId", "0") or "0")
                if 0 <= flid < len(fill_list) and fill_list[flid]:
                    sd_map["fill"] = fill_list[flid]
                bid = int(xe.get("borderId", "0") or "0")
                if 0 <= bid < len(border_list) and border_list[bid]:
                    sd_map["border"] = "1"
                nfid = int(xe.get("numFmtId", "0") or "0")
                if nfid in CODE_TO_NUMFMT and CODE_TO_NUMFMT[nfid] != "general":
                    sd_map["numfmt"] = CODE_TO_NUMFMT[nfid]
                al = xe.find(f"{{{NS_MAIN}}}alignment")
                if al is not None:
                    h = al.get("horizontal", "")
                    if h in ("left", "center", "right", "justify"):
                        sd_map["align"] = h
                    v = al.get("vertical", "")
                    if v in ("top", "center", "bottom"):
                        sd_map["valign"] = "middle" if v == "center" else v
                    if al.get("wrapText") in ("1", "true"):
                        sd_map["wrap"] = "1"
                xf_styles.append(sd_map)

        # Resolve workbook sheets & relationships
        wb_root = etree.fromstring(zf.read("xl/workbook.xml"), parser)
        rel_map: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rr = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"), parser)
            for rel in rr:
                rel_map[rel.get("Id", "")] = rel.get("Target", "")

        sheet_metas = []
        raw_sheets = wb_root.findall(f"{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet")
        if len(raw_sheets) > 12:
            warnings.add("超过 12 个工作表，仅导入前 12 个")
        for idx, sh in enumerate(raw_sheets[:12], 1):
            sid = f"s{idx}"
            sname = re.sub(r"[\x00-\x1f]", "", sh.get("name") or f"Sheet{idx}").strip()[:30] or f"Sheet{idx}"
            sheet_metas.append({"id": sid, "name": sname})
            rid = sh.get(f"{{{NS_REL}}}id", "")
            target = rel_map.get(rid, f"worksheets/sheet{idx}.xml").lstrip("/")
            path = target if target.startswith("xl/") else f"xl/{target}"
            if path not in names:
                continue
            ws = etree.fromstring(zf.read(path), parser)
            pref = _sheet_prefix(sid)

            # Freeze panes (X01)
            pane = ws.find(f"{{{NS_MAIN}}}sheetViews/{{{NS_MAIN}}}sheetView/{{{NS_MAIN}}}pane")
            if pane is not None and pane.get("state") in ("frozen", "frozenSplit"):
                fc = min(25, max(0, int(float(pane.get("xSplit", "0") or "0"))))
                fr = min(99, max(0, int(float(pane.get("ySplit", "0") or "0"))))
                if fr > 0 or fc > 0:
                    values[pref + "freeze"] = f"{fr},{fc}"

            # Column widths
            for col_el in ws.findall(f"{{{NS_MAIN}}}cols/{{{NS_MAIN}}}col"):
                try:
                    c_min = int(col_el.get("min", "0"))
                    c_max = int(col_el.get("max", "0"))
                    w_ch = float(col_el.get("width", "0"))
                except ValueError:
                    continue
                px = min(420, max(36, round(w_ch * 7.5)))
                for ci in range(max(1, c_min), min(26, c_max) + 1):
                    values[pref + f"colW:{COLS[ci - 1]}"] = str(px)

            # Rows & cells
            for row_el in ws.findall(f"{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
                r_str = row_el.get("r", "")
                if not r_str.isdigit():
                    continue
                r_num = int(r_str)
                if r_num < 1 or r_num > 100:
                    warnings.add("超过 100 行的数据未导入")
                    continue
                ht = row_el.get("ht")
                if ht:
                    try:
                        rh_px = min(200, max(18, round(float(ht) * 4 / 3)))
                        values[pref + f"rowH:{r_num}"] = str(rh_px)
                    except ValueError:
                        pass
                for c_el in row_el.findall(f"{{{NS_MAIN}}}c"):
                    ref = c_el.get("r", "")
                    parsed = _parse_cell_ref(ref)
                    if not parsed or parsed[0] >= 26 or parsed[1] > 100:
                        warnings.add("超过 Z 列或 100 行的单元格未导入")
                        continue
                    bare = f"{COLS[parsed[0]]}{parsed[1]}"
                    full = pref + bare
                    f_el = c_el.find(f"{{{NS_MAIN}}}f")
                    v_el = c_el.find(f"{{{NS_MAIN}}}v")
                    ctype = c_el.get("t", "")
                    val = ""
                    if f_el is not None and f_el.text:
                        val = "=" + f_el.text.strip()
                    elif ctype == "s" and v_el is not None and (v_el.text or "").isdigit():
                        si = int(v_el.text)
                        val = shared_strings[si] if 0 <= si < len(shared_strings) else ""
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c_el.iter(f"{{{NS_MAIN}}}t"))
                    elif v_el is not None and v_el.text is not None:
                        val = v_el.text
                    val = re.sub(r"[\x00-\x08\x0b-\x1f]", "", val)[:4000]
                    if val != "":
                        values[full] = val
                    s_attr = c_el.get("s")
                    if s_attr and s_attr.isdigit():
                        si = int(s_attr)
                        if 0 <= si < len(xf_styles):
                            for sk, sv in xf_styles[si].items():
                                values[full + "@" + sk] = sv

            # Merged cells
            for mc in ws.findall(f"{{{NS_MAIN}}}mergeCells/{{{NS_MAIN}}}mergeCell"):
                mref = mc.get("ref", "")
                if ":" not in mref:
                    continue
                a_ref, b_ref = mref.split(":", 1)
                p1, p2 = _parse_cell_ref(a_ref), _parse_cell_ref(b_ref)
                if not p1 or not p2 or p2[0] >= 26 or p2[1] > 100:
                    continue
                sc = p2[0] - p1[0] + 1
                sr = p2[1] - p1[1] + 1
                if sc > 1 or sr > 1:
                    values[f"{pref}{COLS[p1[0]]}{p1[1]}@span"] = f"{sc}x{sr}"

        if sheet_metas:
            values["sheets"] = json.dumps(sheet_metas, ensure_ascii=False, separators=(",", ":"))
    return values, sorted(warnings)
