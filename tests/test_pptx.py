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

from PIL import Image

from office.demo import actors
from office.pptx_io import read_pptx, write_pptx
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


if __name__ == "__main__":
    unittest.main()
