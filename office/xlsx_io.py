"""Native, security-hardened OOXML .xlsx import and export (zero external deps beyond lxml)."""

from __future__ import annotations

import io
import json
import math
import re
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from lxml import etree

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_CUSTOM_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
FMTID_USER_DEFINED = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"

COLS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
_RANGE_RE = re.compile(r"^[A-Z]{1,3}[1-9]\d{0,5}(?::[A-Z]{1,3}[1-9]\d{0,5})?$")
_NAME_KEY_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]{0,31}$")
_ID_RE = re.compile(r"^[\w-]{1,32}$")
_SHEET_ID_RE = re.compile(r"^s[1-9]\d?$")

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


def _parse_num_str(raw: str) -> int | float | None:
    s = raw.strip()
    if not s:
        return None
    try:
        n = float(s)
    except ValueError:
        return None
    if not math.isfinite(n):
        return None
    return int(n) if n.is_integer() and "." not in s else n


def _fmt_num(val: float) -> str:
    if isinstance(val, int) or (isinstance(val, float) and val.is_integer()):
        return str(int(val))
    return str(val)


def _clean_range_ref(ref: str) -> str:
    clean = ref.strip().replace("$", "").upper()
    if "!" in clean:
        clean = clean.split("!", 1)[1]
    if not _RANGE_RE.fullmatch(clean):
        return ""
    parts = clean.split(":")
    for part in parts:
        parsed = _parse_cell_ref(part)
        if not parsed or parsed[0] >= 26 or parsed[1] > 100:
            return ""
    return clean


def _parse_dv_json(raw: str) -> list[dict]:
    if not raw:
        return []
    try:
        data = json.loads(raw)
    except ValueError:
        return []
    if not isinstance(data, list):
        return []
    out: list[dict] = []
    for item in data[:30]:
        if not isinstance(item, dict):
            continue
        kind = item.get("kind")
        if kind not in ("list", "number", "length"):
            continue
        sheet = item.get("sheet", "s1")
        if not isinstance(sheet, str) or not _SHEET_ID_RE.fullmatch(sheet):
            continue
        rng = _clean_range_ref(str(item.get("range", "")))
        if not rng:
            continue
        entry: dict = {
            "id": str(item.get("id") or f"dv{len(out) + 1}")[:32],
            "sheet": sheet,
            "range": rng,
            "kind": kind,
        }
        if kind == "list":
            opts = item.get("options")
            if not isinstance(opts, list):
                continue
            clean_opts = [
                re.sub(r"[\x00-\x1f\",]", "", str(o)).strip()[:80]
                for o in opts[:50]
            ]
            clean_opts = [o for o in clean_opts if o]
            if not clean_opts:
                continue
            entry["options"] = clean_opts
        else:
            mn = item.get("min")
            mx = item.get("max")
            if isinstance(mn, (int, float)) and not isinstance(mn, bool):
                entry["min"] = mn
            if isinstance(mx, (int, float)) and not isinstance(mx, bool):
                entry["max"] = mx
            if "min" not in entry and "max" not in entry:
                continue
        prompt = item.get("prompt")
        if isinstance(prompt, str) and prompt.strip():
            entry["prompt"] = re.sub(r"[\x00-\x1f]", "", prompt).strip()[:200]
        out.append(entry)
    return out


def _parse_names_json(raw: str) -> dict[str, str]:
    if not raw:
        return {}
    try:
        data = json.loads(raw)
    except ValueError:
        return {}
    if not isinstance(data, dict):
        return {}
    out: dict[str, str] = {}
    for k, v in data.items():
        if len(out) >= 40:
            break
        if not isinstance(k, str) or not _NAME_KEY_RE.fullmatch(k):
            continue
        if not isinstance(v, str):
            continue
        ref = re.sub(r"[\x00-\x1f]", "", v).strip().lstrip("=")[:120]
        if ref:
            out[k] = ref
    return out


def _parse_charts_json(raw: str) -> list[dict]:
    if not raw:
        return []
    try:
        data = json.loads(raw)
    except ValueError:
        return []
    if not isinstance(data, list):
        return []
    out: list[dict] = []
    for item in data[:8]:
        if not isinstance(item, dict):
            continue
        ctype = item.get("type")
        if ctype not in ("bar", "line", "pie"):
            continue
        sheet = item.get("sheet", "s1")
        if not isinstance(sheet, str) or not _SHEET_ID_RE.fullmatch(sheet):
            continue
        rng = re.sub(r"[\x00-\x1f]", "", str(item.get("range", ""))).strip()[:60]
        if not rng:
            continue
        cid = str(item.get("id") or f"ch{len(out) + 1}")
        if not _ID_RE.fullmatch(cid):
            cid = f"ch{len(out) + 1}"
        title = re.sub(r"[\x00-\x1f]", "", str(item.get("title", ""))).strip()[:80]
        entry: dict = {
            "id": cid,
            "sheet": sheet,
            "type": ctype,
            "title": title,
            "range": rng,
        }
        for geom_key, lo, hi in (("x", 0, 2000), ("y", 0, 2000), ("w", 100, 1200), ("h", 100, 1200)):
            gv = item.get(geom_key)
            if isinstance(gv, (int, float)) and not isinstance(gv, bool) and lo <= gv <= hi:
                entry[geom_key] = gv
        out.append(entry)
    return out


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

    dv_rules = _parse_dv_json(values.get("dv", ""))
    defined_names = _parse_names_json(values.get("names", ""))
    charts = _parse_charts_json(values.get("charts", ""))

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

        # Data validations (X25)
        sheet_dvs = [r for r in dv_rules if r["sheet"] == sid]
        if sheet_dvs:
            dvs_el = etree.SubElement(ws, f"{{{NS_MAIN}}}dataValidations", count=str(len(sheet_dvs)))
            for rule in sheet_dvs:
                kind = rule["kind"]
                dv_type = "list" if kind == "list" else ("decimal" if kind == "number" else "textLength")
                attrs: dict[str, str] = {
                    "type": dv_type,
                    "allowBlank": "1",
                    "sqref": rule["range"],
                    "showErrorMessage": "1",
                }
                if rule.get("prompt"):
                    attrs["showInputMessage"] = "1"
                    attrs["prompt"] = rule["prompt"]
                if kind == "list":
                    dv_el = etree.SubElement(dvs_el, f"{{{NS_MAIN}}}dataValidation", **attrs)
                    f1 = etree.SubElement(dv_el, f"{{{NS_MAIN}}}formula1")
                    f1.text = '"' + ",".join(rule["options"]) + '"'
                else:
                    has_min = "min" in rule
                    has_max = "max" in rule
                    if has_min and has_max:
                        attrs["operator"] = "between"
                    elif has_min:
                        attrs["operator"] = "greaterThanOrEqual"
                    else:
                        attrs["operator"] = "lessThanOrEqual"
                    dv_el = etree.SubElement(dvs_el, f"{{{NS_MAIN}}}dataValidation", **attrs)
                    if has_min and has_max:
                        f1 = etree.SubElement(dv_el, f"{{{NS_MAIN}}}formula1")
                        f1.text = _fmt_num(rule["min"])
                        f2 = etree.SubElement(dv_el, f"{{{NS_MAIN}}}formula2")
                        f2.text = _fmt_num(rule["max"])
                    elif has_min:
                        f1 = etree.SubElement(dv_el, f"{{{NS_MAIN}}}formula1")
                        f1.text = _fmt_num(rule["min"])
                    else:
                        f1 = etree.SubElement(dv_el, f"{{{NS_MAIN}}}formula1")
                        f1.text = _fmt_num(rule["max"])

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
    if defined_names:
        dns_el = etree.SubElement(wb, f"{{{NS_MAIN}}}definedNames")
        for nm, ref in defined_names.items():
            dn_el = etree.SubElement(dns_el, f"{{{NS_MAIN}}}definedName", name=nm)
            dn_el.text = ref

    root_rels = etree.Element(f"{{{NS_PKG_REL}}}Relationships", nsmap={None: NS_PKG_REL})
    etree.SubElement(
        root_rels,
        f"{{{NS_PKG_REL}}}Relationship",
        Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        Target="xl/workbook.xml",
    )
    custom_props_xml: bytes | None = None
    if charts:
        etree.SubElement(
            root_rels,
            f"{{{NS_PKG_REL}}}Relationship",
            Id="rId2",
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
            Target="docProps/custom.xml",
        )
        etree.SubElement(
            ct,
            f"{{{NS_CT}}}Override",
            PartName="/docProps/custom.xml",
            ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml",
        )
        cp_root = etree.Element(
            f"{{{NS_CUSTOM_PROPS}}}Properties",
            nsmap={None: NS_CUSTOM_PROPS, "vt": NS_VT},
        )
        prop_el = etree.SubElement(
            cp_root,
            f"{{{NS_CUSTOM_PROPS}}}property",
            fmtid=FMTID_USER_DEFINED,
            pid="2",
            name="core_office_charts",
        )
        vt_el = etree.SubElement(prop_el, f"{{{NS_VT}}}lpwstr")
        vt_el.text = json.dumps(charts, ensure_ascii=False, separators=(",", ":"))
        custom_props_xml = etree.tostring(cp_root, encoding="UTF-8", xml_declaration=True)

    out = io.BytesIO()
    with ZipFile(out, "w", ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", etree.tostring(ct, encoding="UTF-8", xml_declaration=True))
        zf.writestr("_rels/.rels", etree.tostring(root_rels, encoding="UTF-8", xml_declaration=True))
        zf.writestr("xl/workbook.xml", etree.tostring(wb, encoding="UTF-8", xml_declaration=True))
        zf.writestr("xl/_rels/workbook.xml.rels", etree.tostring(wb_rels, encoding="UTF-8", xml_declaration=True))
        zf.writestr("xl/styles.xml", etree.tostring(ss, encoding="UTF-8", xml_declaration=True))
        if custom_props_xml is not None:
            zf.writestr("docProps/custom.xml", custom_props_xml)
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
        dv_rules: list[dict] = []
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

            # Data validations (X25)
            for dv_el in ws.findall(f"{{{NS_MAIN}}}dataValidations/{{{NS_MAIN}}}dataValidation"):
                if len(dv_rules) >= 30:
                    break
                dv_type = dv_el.get("type", "")
                if dv_type == "list":
                    kind = "list"
                elif dv_type in ("decimal", "whole"):
                    kind = "number"
                elif dv_type == "textLength":
                    kind = "length"
                else:
                    continue
                sqref_raw = (dv_el.get("sqref") or "").strip()
                f1_el = dv_el.find(f"{{{NS_MAIN}}}formula1")
                f2_el = dv_el.find(f"{{{NS_MAIN}}}formula2")
                f1_txt = (f1_el.text or "").strip() if f1_el is not None else ""
                f2_txt = (f2_el.text or "").strip() if f2_el is not None else ""
                prompt_txt = re.sub(r"[\x00-\x1f]", "", dv_el.get("prompt") or "").strip()[:200]
                for part in sqref_raw.split():
                    if len(dv_rules) >= 30:
                        break
                    clean_rng = _clean_range_ref(part)
                    if not clean_rng:
                        continue
                    rule: dict = {
                        "id": f"dv{len(dv_rules) + 1}",
                        "sheet": sid,
                        "range": clean_rng,
                        "kind": kind,
                    }
                    if kind == "list":
                        inner = f1_txt[1:-1] if len(f1_txt) >= 2 and f1_txt[0] == '"' and f1_txt[-1] == '"' else f1_txt
                        opts = [
                            re.sub(r"[\x00-\x1f\"]", "", o).strip()[:80]
                            for o in inner.split(",")
                        ]
                        opts = [o for o in opts if o][:50]
                        if not opts:
                            continue
                        rule["options"] = opts
                    else:
                        op = dv_el.get("operator") or ("between" if f2_txt else "greaterThanOrEqual")
                        n1 = _parse_num_str(f1_txt)
                        n2 = _parse_num_str(f2_txt)
                        if op == "between":
                            if n1 is not None:
                                rule["min"] = n1
                            if n2 is not None:
                                rule["max"] = n2
                        elif op in ("greaterThanOrEqual", "greaterThan"):
                            if n1 is not None:
                                rule["min"] = n1
                        elif op in ("lessThanOrEqual", "lessThan"):
                            if n1 is not None:
                                rule["max"] = n1
                        elif op == "equal" and n1 is not None:
                            rule["min"] = n1
                            rule["max"] = n1
                        if "min" not in rule and "max" not in rule:
                            continue
                    if prompt_txt:
                        rule["prompt"] = prompt_txt
                    dv_rules.append(rule)

        if sheet_metas:
            values["sheets"] = json.dumps(sheet_metas, ensure_ascii=False, separators=(",", ":"))
        if dv_rules:
            values["dv"] = json.dumps(dv_rules, ensure_ascii=False, separators=(",", ":"))

        # Defined names (X20)
        defined_names: dict[str, str] = {}
        for dn_el in wb_root.findall(f"{{{NS_MAIN}}}definedNames/{{{NS_MAIN}}}definedName"):
            if len(defined_names) >= 40:
                break
            if dn_el.get("hidden") in ("1", "true"):
                continue
            nm = (dn_el.get("name") or "").strip()
            if nm.startswith("_xlnm.") or not _NAME_KEY_RE.fullmatch(nm):
                continue
            ref = re.sub(r"[\x00-\x1f]", "", dn_el.text or "").strip().lstrip("=")[:120]
            if ref:
                defined_names[nm] = ref
        if defined_names:
            values["names"] = json.dumps(defined_names, ensure_ascii=False, separators=(",", ":"))

        # Persisted charts via docProps/custom.xml (X27)
        if "docProps/custom.xml" in names:
            try:
                cp_root = etree.fromstring(zf.read("docProps/custom.xml"), parser)
                for prop_el in cp_root.findall(f"{{{NS_CUSTOM_PROPS}}}property"):
                    if prop_el.get("name") == "core_office_charts":
                        vt_el = prop_el.find(f"{{{NS_VT}}}lpwstr")
                        if vt_el is not None and vt_el.text:
                            parsed_charts = _parse_charts_json(vt_el.text)
                            if parsed_charts:
                                values["charts"] = json.dumps(
                                    parsed_charts, ensure_ascii=False, separators=(",", ":")
                                )
                        break
            except etree.XMLSyntaxError:
                warnings.add("自定义属性 XML 解析失败")
    return values, sorted(warnings)
