"""Bounded import for drive drafts. Always export to a new sibling file."""

import json
import re
from io import BytesIO
from zipfile import ZipFile

from . import docx_io, word
from .store import dump, validate

LIMIT = 16_000_000


class ReadOnlyPreview(Exception):
    """A complete text view for files outside the editable grid."""

    def __init__(self, sheets):
        self.sheets = sheets


class PreviewLimit(ValueError):
    pass


def read_sheets(book):
    if len(book.worksheets) > 64:
        raise PreviewLimit("预览最多支持 64 张工作表")
    sheets = []
    count = size = 0
    editable = len(book.worksheets) <= 12
    for sheet in book.worksheets:
        if sheet.sheet_state != "visible":
            editable = False
            continue
        rows = []
        width = 0
        # Ignore stale dimensions and formatting on otherwise empty cells.
        sheet.reset_dimensions()
        for scanned, row in enumerate(sheet.iter_rows(), 1):
            if scanned > 1_048_576:
                raise PreviewLimit("工作表行范围过大")
            cells = {}
            for cell in row:
                if cell.value is None:
                    continue
                value = str(cell.value)
                count += 1
                size += len(value.encode())
                if count > 250_000 or size > 8_000_000:
                    raise PreviewLimit("预览最多支持 25 万个非空单元格和 8 MB 文本")
                if cell.row > 100_000 or cell.column > 256:
                    raise PreviewLimit("预览范围为前 10 万行、256 列")
                if cell.row > 100 or cell.column > 26 or len(value) > 3999:
                    editable = False
                if cell.data_type != "f" and value.startswith("="):
                    value = "'" + value
                cells[cell.column] = value
                number = cell.row
                width = max(width, cell.column)
            if cells:
                rows.append([number, cells])
        sheets.append({"name": sheet.title, "width": width, "rows": rows})
    if not sheets:
        raise PreviewLimit("没有可见的工作表")
    if not editable or size > 450_000:
        raise ReadOnlyPreview(sheets)
    return sheets


def inspect_package(data, fmt):
    if not 0 < len(data) <= LIMIT:
        raise ValueError
    with ZipFile(BytesIO(data)) as z:
        names = z.namelist()
        main = {
            "xlsx": "xl/workbook.xml",
            "pptx": "ppt/presentation.xml",
            "docx": "word/document.xml",
        }
        if (
            len(names) > 1500
            or len(names) != len(set(names))
            or main[fmt] not in names
            or sum(i.file_size for i in z.infolist()) > 32000000
        ):
            raise ValueError
        for n in names:
            k = n.lower()
            if any(
                t in k
                for t in (
                    "vbaproject",
                    "activex",
                    "embeddings/",
                    "../",
                    "externallinks/",
                )
            ):
                raise ValueError
            if k.endswith((".xml", ".rels")):
                blob = z.read(n)
                if re.search(rb"<!DOCTYPE|<!ENTITY|\x00", blob, re.IGNORECASE):
                    raise ValueError


def import_file(data, fmt):
    inspect_package(data, fmt)
    values = {}
    warnings = []
    if fmt == "docx":
        m, warnings = docx_io.read_docx(data)
        values = {"body": word.text_of(m), "_word": word.encode(m)}
    elif fmt == "xlsx":
        from openpyxl import load_workbook

        book = load_workbook(BytesIO(data), read_only=True, keep_links=False)
        try:
            from openpyxl.utils import get_column_letter

            sheets = []
            preview = read_sheets(book)
            for i, sheet in enumerate(preview, 1):
                sheets.append({"id": f"s{i}", "name": sheet["name"][:30]})
                prefix = "" if i == 1 else f"s{i}!"
                for number, cells in sheet["rows"]:
                    for column, value in cells.items():
                        values[f"{prefix}{get_column_letter(column)}{number}"] = value
            values["sheets"] = dump(sheets)
            warnings.append(
                "仅导入单元格内容和常用公式，样式、合并、图表和复杂公式可能不一致。"
            )
        finally:
            book.close()
    else:
        from pptx import Presentation

        deck = Presentation(BytesIO(data))
        if not 1 <= len(deck.slides) <= 500:
            raise PreviewLimit("演示预览支持 1 至 500 页")
        values["slides"] = str(len(deck.slides))
        for i, slide in enumerate(deck.slides, 1):
            title = slide.shapes.title
            parts = []
            for shape in slide.shapes:
                if title is not None and shape.shape_id == title.shape_id:
                    continue
                if shape.has_text_frame and shape.text:
                    parts.append(shape.text)
                if shape.has_table:
                    parts.extend(
                        "  ".join(c.text for c in row.cells) for row in shape.table.rows
                    )
            values[f"title:{i}"] = title.text if title is not None else ""
            values[f"subtitle:{i}"] = "\n".join(parts)
            values[f"layout:{i}"] = "content"
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                values[f"notes:{i}"] = slide.notes_slide.notes_text_frame.text
        warnings.append(
            "演示按标题、文字、表格文本和备注打开，图片、动画和原版式不保留。"
        )
        if (
            len(deck.slides) > 100
            or any(len(text) > 4000 for text in values.values())
            or len(dump(values).encode()) > 550000
        ):
            rows = [
                [
                    i,
                    {
                        1: values[f"title:{i}"],
                        2: values[f"subtitle:{i}"],
                        3: values.get(f"notes:{i}", ""),
                    },
                ]
                for i in range(1, len(deck.slides) + 1)
            ]
            if len(dump(rows).encode()) > 8_000_000:
                raise PreviewLimit("演示预览最多支持 8 MB 文本")
            raise ReadOnlyPreview([{"name": "幻灯片", "width": 3, "rows": rows}])
    if fmt == "xlsx" and len(dump(values).encode()) > 550000:
        raise ReadOnlyPreview(preview)
    if fmt != "docx":
        for key, val in values.items():
            if key != "slides":  # Already bounded by the number of imported slides.
                validate(fmt, key, val, {"values": values})
    if len(dump(values).encode()) > 550000:
        raise ValueError
    return values, warnings


def export_file(values, fmt):
    v = values
    if fmt == "docx":
        return docx_io.write_docx(
            json.loads(v["_word"])
            if v.get("_word")
            else word.plain(v.get("body", ""), v)
        )
    stream = BytesIO()
    if fmt == "xlsx":
        from openpyxl import Workbook

        book = Workbook()
        book.remove(book.active)
        for sheet in json.loads(v["sheets"]):
            ws = book.create_sheet(sheet["name"])
            prefix = "" if sheet["id"] == "s1" else sheet["id"] + "!"
            for key, val in v.items():
                if not key.startswith(prefix) or not re.fullmatch(
                    r"[A-Z]\d{1,3}", key[len(prefix) :]
                ):
                    continue
                cell = ws[key[len(prefix) :]]
                if (
                    val.startswith("=")
                    and re.fullmatch(r"=[0-9A-Z +*^/(),.:\-$]+", val, re.IGNORECASE)
                    and not re.search(
                        r"(?i)\b(?!(SUM|AVERAGE|COUNT|MIN|MAX|IF|ROUND)\()[A-Z]+\(", val
                    )
                ):
                    cell.value = val
                elif re.fullmatch(r"-?(?:0|[1-9]\d{0,12})(?:\.\d+)?", val):
                    cell.value = float(val)
                else:
                    cell.value = val.removeprefix("'") if val.startswith("'=") else val
                    cell.data_type = "s"
        book.save(stream)
    else:
        from pptx import Presentation

        deck = Presentation()
        for i in json.loads(v.get("slideOrder") or "[]") or range(
            1, int(v.get("slides", "1")) + 1
        ):
            slide = deck.slides.add_slide(deck.slide_layouts[1])
            slide.shapes.title.text = v.get(f"title:{i}", "")
            slide.placeholders[1].text = "\n".join(
                filter(None, [v.get(f"subtitle:{i}"), v.get(f"extra:{i}")])
            )
            slide.notes_slide.notes_text_frame.text = v.get(f"notes:{i}", "")
        deck.save(stream)
    return stream.getvalue()
