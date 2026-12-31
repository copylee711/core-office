"""Tests for native .pptx OOXML export/import and PowerPoint store shape validation."""

from __future__ import annotations

import base64
import io
import json
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image

from office.demo import actors
from office.pptx_io import NS_A, NS_P, NS_TBL_URI, read_pptx, write_pptx
from office.store import Command, Problem, Store


def _sample_png_data_uri() -> str:
    img = Image.new("RGB", (8, 8), (68, 105, 149))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


class PptxIoTest(unittest.TestCase):
    def test_pptx_roundtrip_multislide_shapes_lock_notes_transitions_and_images(self) -> None:
        shapes1 = [
            {
                "id": "sh1",
                "kind": "rect",
                "x": 60,
                "y": 140,
                "w": 120,
                "h": 80,
                "fill": "#446995",
                "color": "#ffffff",
                "fontSize": 16,
                "text": "模块甲",
                "locked": True,
            },
            {
                "id": "sh2",
                "kind": "circle",
                "x": 300,
                "y": 140,
                "w": 160,
                "h": 80,
                "fill": "#c43e1c",
                "color": "#ffffff",
                "fontSize": 18,
                "text": "模块乙",
                "rot": 90,
            },
            {
                "id": "sh3",
                "kind": "image",
                "x": 540,
                "y": 140,
                "w": 180,
                "h": 120,
                "fill": "",
                "color": "#ffffff",
                "fontSize": 16,
                "text": "",
                "img": _sample_png_data_uri(),
            },
        ]
        values = {
            "slides": "2",
            "slideOrder": "[1,2]",
            "theme": "blue",
            "footer": json.dumps({"text": "季度评审", "showNum": True, "hideTitle": False}, ensure_ascii=False),
            "title:1": "年度产品路线",
            "subtitle:1": "核心目标与里程碑",
            "notes:1": "开场强调 Q2 交付节奏",
            "layout:1": "title",
            "transition:1": "fade",
            "anim:1": "fadeIn",
            "bg:1": "#eef4fb",
            "shapes:1": json.dumps(shapes1, ensure_ascii=False),
            "title:2": "备用附录",
            "subtitle:2": "风险清单",
            "layout:2": "content",
            "transition:2": "slide",
            "hidden:2": "1",
        }
        raw = write_pptx(values)
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            names = set(zf.namelist())
            self.assertIn("ppt/presentation.xml", names)
            self.assertIn("ppt/slides/slide1.xml", names)
            self.assertIn("ppt/slides/slide2.xml", names)
            self.assertIn("ppt/notesSlides/notesSlide1.xml", names)
            self.assertIn("ppt/media/image1.png", names)
            s1_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            s2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
            self.assertIn('noMove="1"', s1_xml)
            self.assertIn('rot="5400000"', s1_xml)
            self.assertIn("<p:fade/>", s1_xml)
            self.assertIn('show="0"', s2_xml)

        parsed, warnings = read_pptx(raw)
        self.assertEqual(warnings, [])
        self.assertEqual(parsed["slides"], "2")
        self.assertEqual(parsed["theme"], "blue")
        self.assertEqual(json.loads(parsed["footer"])["text"], "季度评审")
        self.assertEqual(parsed["title:1"], "年度产品路线")
        self.assertEqual(parsed["subtitle:1"], "核心目标与里程碑")
        self.assertEqual(parsed["notes:1"], "开场强调 Q2 交付节奏")
        self.assertEqual(parsed["transition:1"], "fade")
        self.assertEqual(parsed["anim:1"], "fadeIn")
        self.assertEqual(parsed["bg:1"], "#eef4fb")
        self.assertEqual(parsed["title:2"], "备用附录")
        self.assertEqual(parsed["hidden:2"], "1")
        self.assertEqual(parsed["transition:2"], "slide")

        out_shapes = json.loads(parsed["shapes:1"])
        self.assertEqual(len(out_shapes), 3)
        self.assertEqual(out_shapes[0]["id"], "sh1")
        self.assertEqual(out_shapes[0]["x"], 60)
        self.assertTrue(out_shapes[0]["locked"])
        self.assertEqual(out_shapes[1]["rot"], 90)
        self.assertEqual(out_shapes[1]["kind"], "circle")
        self.assertEqual(out_shapes[2]["kind"], "image")
        self.assertTrue(out_shapes[2]["img"].startswith("data:image/png;base64,"))

    def test_pptx_security_rejects_xxe_traversal_and_macros(self) -> None:
        with self.assertRaises(ValueError):
            read_pptx(b"not a zip")

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr("../evil.xml", "<a/>")
        with self.assertRaises(ValueError):
            read_pptx(buf.getvalue())

        buf2 = io.BytesIO()
        with zipfile.ZipFile(buf2, "w") as zf:
            zf.writestr("ppt/vbaProject.bin", b"macro")
            zf.writestr("ppt/presentation.xml", "<presentation/>")
        with self.assertRaises(ValueError):
            read_pptx(buf2.getvalue())

        buf3 = io.BytesIO()
        with zipfile.ZipFile(buf3, "w") as zf:
            zf.writestr(
                "ppt/presentation.xml",
                '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><presentation/>',
            )
        with self.assertRaises(ValueError):
            read_pptx(buf3.getvalue())

    def test_store_validates_shape_locked_and_group_fields(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            store = Store(Path(tmp) / "test.db")
            store.create("demo", "pptx", actors["owner"], "pptx")
            auth = lambda _db, _t: actors["owner"]
            valid_shapes = json.dumps(
                [
                    {
                        "id": "s1",
                        "kind": "rect",
                        "x": 100,
                        "y": 100,
                        "w": 150,
                        "h": 90,
                        "fill": "#446995",
                        "text": "锁",
                        "locked": True,
                        "groupId": "grp1",
                    }
                ]
            )
            seq = store.apply(
                "pptx",
                auth,
                Command.model_validate(
                    {"op": uuid.uuid4().hex, "kind": "set", "target": "shapes:1", "value": valid_shapes, "base": 0}
                ),
            )
            self.assertEqual(seq, 1)
            bad_shapes = json.dumps(
                [
                    {
                        "id": "s1",
                        "kind": "rect",
                        "x": 100,
                        "y": 100,
                        "w": 150,
                        "h": 90,
                        "fill": "#446995",
                        "text": "bad",
                        "locked": "yes",
                    }
                ]
            )
            with self.assertRaises(Problem):
                store.apply(
                    "pptx",
                    auth,
                    Command.model_validate(
                        {"op": uuid.uuid4().hex, "kind": "set", "target": "shapes:1", "value": bad_shapes, "base": 1}
                    ),
                )

    def test_pptx_roundtrip_grouped_shapes_grpSp_and_scaled_nested_groups(self) -> None:
        shapes = [
            {
                "id": "g_rect",
                "kind": "rect",
                "x": 80,
                "y": 120,
                "w": 140,
                "h": 80,
                "fill": "#446995",
                "color": "#ffffff",
                "fontSize": 16,
                "text": "组内矩形",
                "groupId": "grp_alpha",
            },
            {
                "id": "solo_tb",
                "kind": "textbox",
                "x": 520,
                "y": 100,
                "w": 200,
                "h": 60,
                "fill": "",
                "color": "#1f2937",
                "fontSize": 18,
                "text": "独立文本框",
            },
            {
                "id": "g_circle",
                "kind": "circle",
                "x": 260,
                "y": 160,
                "w": 120,
                "h": 100,
                "fill": "#c43e1c",
                "color": "#ffffff",
                "fontSize": 16,
                "text": "组内圆形",
                "groupId": "grp_alpha",
            },
            {
                "id": "g_img",
                "kind": "image",
                "x": 500,
                "y": 240,
                "w": 160,
                "h": 110,
                "fill": "",
                "color": "#ffffff",
                "fontSize": 16,
                "text": "",
                "img": _sample_png_data_uri(),
                "groupId": "grp_beta",
            },
            {
                "id": "g_star",
                "kind": "star",
                "x": 700,
                "y": 260,
                "w": 100,
                "h": 100,
                "fill": "#107c41",
                "color": "#ffffff",
                "fontSize": 15,
                "text": "星",
                "groupId": "grp_beta",
            },
        ]
        raw = write_pptx(
            {
                "slides": "1",
                "slideOrder": "[1]",
                "title:1": "组合对象测试",
                "shapes:1": json.dumps(shapes, ensure_ascii=False),
            }
        )
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            s1_xml = zf.read("ppt/slides/slide1.xml")
        root = etree.fromstring(s1_xml)
        grps = root.findall(f".//{{{NS_P}}}spTree/{{{NS_P}}}grpSp")
        self.assertEqual(len(grps), 2)
        grp_descrs = [
            g.find(f"{{{NS_P}}}nvGrpSpPr/{{{NS_P}}}cNvPr").get("descr") for g in grps
        ]
        self.assertEqual(grp_descrs, ["core-group:grp_alpha", "core-group:grp_beta"])
        # Verify group bounding box for grp_alpha: x=80..380 (w=300), y=120..260 (h=140)
        xfrm0 = grps[0].find(f"{{{NS_P}}}grpSpPr/{{{NS_A}}}xfrm")
        self.assertEqual(xfrm0.find(f"{{{NS_A}}}off").get("x"), str(80 * 9525))
        self.assertEqual(xfrm0.find(f"{{{NS_A}}}off").get("y"), str(120 * 9525))
        self.assertEqual(xfrm0.find(f"{{{NS_A}}}ext").get("cx"), str(300 * 9525))
        self.assertEqual(xfrm0.find(f"{{{NS_A}}}ext").get("cy"), str(140 * 9525))

        parsed, warnings = read_pptx(raw)
        self.assertEqual(warnings, [])
        out_shapes = {s["id"]: s for s in json.loads(parsed["shapes:1"])}
        self.assertEqual(len(out_shapes), 5)
        self.assertEqual(out_shapes["g_rect"]["groupId"], "grp_alpha")
        self.assertEqual(out_shapes["g_circle"]["groupId"], "grp_alpha")
        self.assertEqual(out_shapes["g_rect"]["x"], 80)
        self.assertEqual(out_shapes["g_circle"]["x"], 260)
        self.assertEqual(out_shapes["g_circle"]["y"], 160)
        self.assertNotIn("groupId", out_shapes["solo_tb"])
        self.assertEqual(out_shapes["g_img"]["groupId"], "grp_beta")
        self.assertEqual(out_shapes["g_star"]["groupId"], "grp_beta")

        # Mutate grp_alpha xfrm to simulate external PowerPoint scaling/translation (2x wide, shifted)
        xfrm0.find(f"{{{NS_A}}}off").set("x", str(100 * 9525))
        xfrm0.find(f"{{{NS_A}}}off").set("y", str(50 * 9525))
        xfrm0.find(f"{{{NS_A}}}ext").set("cx", str(600 * 9525))
        xfrm0.find(f"{{{NS_A}}}ext").set("cy", str(280 * 9525))
        # chOff remains (80, 120) and chExt remains (300, 140) => scale 2x on x and y
        # g_rect at local (80, 120, 140, 80) -> slide (100, 50, 280, 160)
        # g_circle at local (260, 160, 120, 100) -> slide (100 + 180*2=460, 50 + 40*2=130, 240, 200)
        mut_buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(mut_buf, "w") as zout:
            for item in zin.infolist():
                if item.filename == "ppt/slides/slide1.xml":
                    zout.writestr(item, etree.tostring(root, encoding="UTF-8", xml_declaration=True))
                else:
                    zout.writestr(item, zin.read(item.filename))
        scaled_parsed, _ = read_pptx(mut_buf.getvalue())
        scaled_shapes = {s["id"]: s for s in json.loads(scaled_parsed["shapes:1"])}
        self.assertEqual((scaled_shapes["g_rect"]["x"], scaled_shapes["g_rect"]["y"]), (100, 50))
        self.assertEqual((scaled_shapes["g_rect"]["w"], scaled_shapes["g_rect"]["h"]), (280, 160))
        self.assertEqual((scaled_shapes["g_circle"]["x"], scaled_shapes["g_circle"]["y"]), (460, 130))
        self.assertEqual((scaled_shapes["g_circle"]["w"], scaled_shapes["g_circle"]["h"]), (240, 200))

    def test_pptx_roundtrip_slide_table_graphicFrame(self) -> None:
        shapes = [
            {
                "id": "tbl1",
                "kind": "table",
                "x": 80,
                "y": 140,
                "w": 480,
                "h": 180,
                "fill": "#1e4e79",
                "color": "#1f2937",
                "fontSize": 14,
                "text": "",
                "headerRow": True,
                "rows": [
                    ["指标", "Q1", "Q2"],
                    ["收入", "120万", "158万"],
                    ["毛利率", "42%", "45%"],
                ],
            },
            {
                "id": "tbl2",
                "kind": "table",
                "x": 600,
                "y": 140,
                "w": 280,
                "h": 120,
                "fill": "#107c41",
                "color": "#334155",
                "fontSize": 13,
                "text": "",
                "headerRow": False,
                "locked": True,
                "rows": [
                    ["甲", "乙"],
                    ["1", "2"],
                ],
            },
        ]
        raw = write_pptx(
            {
                "slides": "1",
                "slideOrder": "[1]",
                "title:1": "表格演示",
                "shapes:1": json.dumps(shapes, ensure_ascii=False),
            }
        )
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            s1_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        self.assertIn("<p:graphicFrame>", s1_xml)
        self.assertIn(NS_TBL_URI, s1_xml)
        self.assertIn("<a:tbl>", s1_xml)
        self.assertIn('firstRow="1"', s1_xml)
        self.assertIn('firstRow="0"', s1_xml)
        self.assertIn('val="1E4E79"', s1_xml)
        self.assertIn("毛利率", s1_xml)

        parsed, warnings = read_pptx(raw)
        self.assertEqual(warnings, [])
        out_shapes = json.loads(parsed["shapes:1"])
        self.assertEqual(len(out_shapes), 2)
        t1, t2 = out_shapes[0], out_shapes[1]
        self.assertEqual(t1["kind"], "table")
        self.assertEqual((t1["x"], t1["y"], t1["w"], t1["h"]), (80, 140, 480, 180))
        self.assertTrue(t1["headerRow"])
        self.assertEqual(t1["fill"], "#1e4e79")
        self.assertEqual(
            t1["rows"],
            [["指标", "Q1", "Q2"], ["收入", "120万", "158万"], ["毛利率", "42%", "45%"]],
        )
        self.assertEqual(t2["kind"], "table")
        self.assertFalse(t2["headerRow"])
        self.assertTrue(t2["locked"])
        self.assertEqual(t2["fill"], "#107c41")
        self.assertEqual(t2["rows"], [["甲", "乙"], ["1", "2"]])

    def test_pptx_roundtrip_slide_master_metadata_and_theme(self) -> None:
        master = {
            "titleFont": "微软雅黑",
            "bodyFont": "等线",
            "titleColor": "#1d4ed8",
            "bodyColor": "#334155",
            "accentColor": "#c43e1c",
            "defaultBg": "#f8fafc",
            "logoText": "核心办公 · 研发中心",
        }
        raw = write_pptx(
            {
                "slides": "1",
                "slideOrder": "[1]",
                "title:1": "母版测试页",
                "master": json.dumps(master, ensure_ascii=False),
            }
        )
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
            custom_xml = zf.read("docProps/custom.xml").decode("utf-8")
        self.assertIn('<a:accent1><a:srgbClr val="C43E1C"/></a:accent1>', theme_xml)
        self.assertIn("核心办公 · 研发中心", custom_xml)

        parsed, warnings = read_pptx(raw)
        self.assertEqual(warnings, [])
        self.assertIn("master", parsed)
        self.assertEqual(json.loads(parsed["master"]), master)


if __name__ == "__main__":
    unittest.main()
