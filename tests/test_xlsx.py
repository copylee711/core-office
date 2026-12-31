"""Tests for native .xlsx OOXML export/import and Excel store validation."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path

from office.demo import actors
from office.store import Command, Problem, Store
from office.xlsx_io import read_xlsx, write_xlsx


class XlsxIoTest(unittest.TestCase):
    def test_xlsx_roundtrip_multisheet_formulas_styles_merges_and_freeze(self) -> None:
        values = {
            "sheets": json.dumps([{"id": "s1", "name": "总览"}, {"id": "s2", "name": "明细"}], ensure_ascii=False),
            "A1": "项目",
            "B1": "金额",
            "C1": "合并标题",
            "A2": "设备",
            "B2": "120",
            "A3": "耗材",
            "B3": "80",
            "A4": "合计",
            "B4": "=SUM(B2:B3)",
            "A1@bold": "1",
            "A1@italic": "1",
            "A1@color": "#c00000",
            "A1@fill": "#fff2cc",
            "A1@border": "1",
            "A1@align": "center",
            "A1@valign": "middle",
            "A1@wrap": "1",
            "B2@numfmt": "currency",
            "B4@numfmt": "currency",
            "C1@span": "2x1",
            "colW:A": "140",
            "rowH:1": "32",
            "freeze": "3,2",
            "s2!A1": "关联总计",
            "s2!B1": "=总览!B4",
            "s2!freeze": "1,0",
        }
        raw = write_xlsx(values)
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            names = set(zf.namelist())
            self.assertIn("xl/workbook.xml", names)
            self.assertIn("xl/styles.xml", names)
            self.assertIn("xl/worksheets/sheet1.xml", names)
            self.assertIn("xl/worksheets/sheet2.xml", names)
            s1_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn('state="frozen"', s1_xml)
            self.assertIn('xSplit="2"', s1_xml)
            self.assertIn('ySplit="3"', s1_xml)
            self.assertIn('topLeftCell="C4"', s1_xml)
            self.assertIn("<f>SUM(B2:B3)</f>", s1_xml)
            self.assertIn('ref="C1:D1"', s1_xml)

        parsed, warnings = read_xlsx(raw)
        self.assertEqual(warnings, [])
        self.assertEqual(json.loads(parsed["sheets"]), [{"id": "s1", "name": "总览"}, {"id": "s2", "name": "明细"}])
        self.assertEqual(parsed["A1"], "项目")
        self.assertEqual(parsed["B2"], "120")
        self.assertEqual(parsed["B4"], "=SUM(B2:B3)")
        self.assertEqual(parsed["A1@bold"], "1")
        self.assertEqual(parsed["A1@italic"], "1")
        self.assertEqual(parsed["A1@color"].lower(), "#c00000")
        self.assertEqual(parsed["A1@fill"].lower(), "#fff2cc")
        self.assertEqual(parsed["A1@border"], "1")
        self.assertEqual(parsed["A1@align"], "center")
        self.assertEqual(parsed["A1@valign"], "middle")
        self.assertEqual(parsed["A1@wrap"], "1")
        self.assertEqual(parsed["B2@numfmt"], "currency")
        self.assertEqual(parsed["C1@span"], "2x1")
        self.assertEqual(parsed["freeze"], "3,2")
        self.assertEqual(parsed["s2!A1"], "关联总计")
        self.assertEqual(parsed["s2!B1"], "=总览!B4")
        self.assertEqual(parsed["s2!freeze"], "1,0")
        self.assertTrue(int(parsed["colW:A"]) >= 120)
        self.assertTrue(int(parsed["rowH:1"]) >= 28)

    def test_xlsx_security_rejects_xxe_traversal_and_macros(self) -> None:
        with self.assertRaises(ValueError):
            read_xlsx(b"not a zip")

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("../evil.xml", "<a/>")
        with self.assertRaises(ValueError):
            read_xlsx(buf.getvalue())

        buf2 = io.BytesIO()
        with zipfile.ZipFile(buf2, "w") as zf:
            zf.writestr("xl/vbaProject.bin", b"macro")
            zf.writestr("xl/workbook.xml", "<workbook/>")
        with self.assertRaises(ValueError):
            read_xlsx(buf2.getvalue())

        buf3 = io.BytesIO()
        with zipfile.ZipFile(buf3, "w") as zf:
            zf.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><workbook/>',
            )
        with self.assertRaises(ValueError):
            read_xlsx(buf3.getvalue())

        buf4 = io.BytesIO()
        with zipfile.ZipFile(buf4, "w") as zf:
            zf.writestr("xl/workbook.xml", "<workbook/>")
            zf.writestr(
                "docProps/custom.xml",
                '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><Properties/>',
            )
        with self.assertRaises(ValueError):
            read_xlsx(buf4.getvalue())

    def test_xlsx_roundtrip_data_validation_defined_names_and_charts(self) -> None:
        dv_rules = [
            {
                "id": "dv1",
                "sheet": "s1",
                "range": "C2:C5",
                "kind": "list",
                "options": ["待办", "进行中", "已完成"],
                "prompt": "请选择状态",
            },
            {
                "id": "dv2",
                "sheet": "s1",
                "range": "D2",
                "kind": "number",
                "min": 1,
                "max": 100,
            },
            {
                "id": "dv3",
                "sheet": "s2",
                "range": "A2:A10",
                "kind": "length",
                "min": 2,
                "max": 20,
            },
        ]
        defined_names = {
            "Items": "Sheet1!B2:B3",
            "TaxRate": "C1",
            "Total_Budget": "Sheet1!B4",
        }
        charts = [
            {
                "id": "ch1",
                "sheet": "s1",
                "type": "pie",
                "title": "费用占比",
                "range": "A2:B3",
                "x": 20,
                "y": 40,
                "w": 320,
                "h": 220,
            },
            {
                "id": "ch2",
                "sheet": "s2",
                "type": "bar",
                "title": "月度汇总",
                "range": "A1:B4",
            },
        ]
        values = {
            "sheets": json.dumps([{"id": "s1", "name": "Sheet1"}, {"id": "s2", "name": "明细"}], ensure_ascii=False),
            "A2": "设备",
            "B2": "120",
            "A3": "耗材",
            "B3": "80",
            "B4": "=SUM(Items)",
            "dv": json.dumps(dv_rules, ensure_ascii=False),
            "names": json.dumps(defined_names, ensure_ascii=False),
            "charts": json.dumps(charts, ensure_ascii=False),
        }
        raw = write_xlsx(values)
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            znames = set(zf.namelist())
            self.assertIn("docProps/custom.xml", znames)
            ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
            self.assertIn('PartName="/docProps/custom.xml"', ct_xml)
            self.assertIn("custom-properties+xml", ct_xml)
            rels_xml = zf.read("_rels/.rels").decode("utf-8")
            self.assertIn("relationships/custom-properties", rels_xml)
            self.assertIn('Target="docProps/custom.xml"', rels_xml)

            wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
            self.assertIn("<definedNames>", wb_xml)
            self.assertIn('name="Items"', wb_xml)
            self.assertIn(">Sheet1!B2:B3</definedName>", wb_xml)
            self.assertIn('name="TaxRate"', wb_xml)

            s1_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn("<dataValidations", s1_xml)
            self.assertIn('type="list"', s1_xml)
            self.assertIn('allowBlank="1"', s1_xml)
            self.assertIn('sqref="C2:C5"', s1_xml)
            self.assertIn('"待办,进行中,已完成"', s1_xml)
            self.assertIn('type="decimal"', s1_xml)
            self.assertIn('sqref="D2"', s1_xml)
            self.assertIn("<formula1>1</formula1>", s1_xml)
            self.assertIn("<formula2>100</formula2>", s1_xml)

            s2_xml = zf.read("xl/worksheets/sheet2.xml").decode("utf-8")
            self.assertIn('type="textLength"', s2_xml)
            self.assertIn('sqref="A2:A10"', s2_xml)

        parsed, warnings = read_xlsx(raw)
        self.assertEqual(warnings, [])
        self.assertEqual(json.loads(parsed["names"]), defined_names)
        self.assertEqual(json.loads(parsed["charts"]), charts)
        parsed_dv = json.loads(parsed["dv"])
        self.assertEqual(len(parsed_dv), 3)
        self.assertEqual(parsed_dv[0]["sheet"], "s1")
        self.assertEqual(parsed_dv[0]["range"], "C2:C5")
        self.assertEqual(parsed_dv[0]["kind"], "list")
        self.assertEqual(parsed_dv[0]["options"], ["待办", "进行中", "已完成"])
        self.assertEqual(parsed_dv[0]["prompt"], "请选择状态")
        self.assertEqual(parsed_dv[1]["kind"], "number")
        self.assertEqual(parsed_dv[1]["min"], 1)
        self.assertEqual(parsed_dv[1]["max"], 100)
        self.assertEqual(parsed_dv[2]["sheet"], "s2")
        self.assertEqual(parsed_dv[2]["kind"], "length")
        self.assertEqual(parsed_dv[2]["min"], 2)
        self.assertEqual(parsed_dv[2]["max"], 20)

    def test_store_validates_freeze_targets(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            store = Store(Path(tmp) / "test.db")
            store.create("demo", "xlsx", actors["owner"], "xlsx")
            auth = lambda _db, _t: actors["owner"]
            seq1 = store.apply(
                "xlsx",
                auth,
                Command.model_validate({"op": uuid.uuid4().hex, "kind": "set", "target": "freeze", "value": "3,2", "base": 0}),
            )
            self.assertEqual(seq1, 1)
            seq2 = store.apply(
                "xlsx",
                auth,
                Command.model_validate(
                    {"op": uuid.uuid4().hex, "kind": "set", "target": "s2!freeze", "value": "1,0", "base": 0}
                ),
            )
            self.assertEqual(seq2, 2)
            with self.assertRaises(Problem):
                store.apply(
                    "xlsx",
                    auth,
                    Command.model_validate(
                        {"op": uuid.uuid4().hex, "kind": "set", "target": "freeze", "value": "bad", "base": 1}
                    ),
                )
            with self.assertRaises(Problem):
                store.apply(
                    "xlsx",
                    auth,
                    Command.model_validate(
                        {"op": uuid.uuid4().hex, "kind": "set", "target": "freeze", "value": "100,0", "base": 1}
                    ),
                )


if __name__ == "__main__":
    unittest.main()
