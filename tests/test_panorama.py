"""Check nested departments, equal boxes, updates and editable slide exports."""

from dataclasses import replace
from io import BytesIO
from unittest import TestCase
from zipfile import ZipFile

from lxml import etree as E

from chart import BOX_SIZE, ppt
from panorama import panorama, panoramas
from roster import Tree, change
from test_layout import row


def team(key, parent):
    return replace(row(key, parent, "测试组" + key), kind="处/组")


class Panorama(TestCase):
    def setUp(self):
        rows = [
            replace(row("R", "", "集团"), kind="集团"),
            row("D", "R", "示例部", "负责人"),
            row("A", "D", "秘书", "秘书", job=True),
            replace(row("E", "R", "其他事业部"), kind="事业部"),
        ]
        for i in range(10):
            key = f"K{i}"
            rows.append(team(key, "D"))
            if not i:
                rows.append(team("B", key))
                key = "B"
            for j in range(11 + i % 3):
                rows.append(row(f"M{i}_{j}", key, "专员", "专员", job=True))
        self.tree = Tree(rows)

    def test_complete_tree(self):
        page, other = panoramas(self.tree)
        self.assertEqual((page["root"], other["root"]), ("D", "E"))
        self.assertEqual(page["staff"], self.tree.counts["在职"])
        self.assertEqual(other["staff"], 0)
        self.assertNotIn("含负责人", other["tip"])
        boxes = page["boxes"]
        self.assertCountEqual([b["id"] for b in boxes], set(self.tree.by) - {"R", "E"})
        by = {b["id"]: b for b in boxes}
        self.assertEqual(by["A"]["style"], "assistant")
        self.assertGreater(by["A"]["x"], by["D"]["x"])
        self.assertLess(by["A"]["y"], by["K0"]["y"])
        self.assertEqual(len({(b["w"], b["h"]) for b in boxes}), 1)
        w, h = boxes[0]["w"], boxes[0]["h"]
        self.assertLess(w, BOX_SIZE[0])
        self.assertLess(h, BOX_SIZE[1])
        for j, b in enumerate(boxes):
            x, y = b["x"], b["y"]
            self.assertTrue(0 <= x < x + w <= 960 and 0 <= y < y + h <= 482)
            for a in boxes[:j]:
                self.assertTrue(abs(a["x"] - x) >= w or abs(a["y"] - y) >= h)
            for u, v, U, V in page["lines"]:
                self.assertTrue(
                    max(u, U) <= x + 0.01
                    or min(u, U) >= x + w - 0.01
                    or max(v, V) <= y + 0.01
                    or min(v, V) >= y + h - 0.01
                )

    def test_update(self):
        t = self.tree
        changed, n = change(t, "新增", "示例甲", "K1", "专员", "上海")
        new = panorama(changed, "D")
        self.assertIn(n.id, [b["id"] for b in new["boxes"]])
        self.assertEqual(new["staff"], panorama(t, "D")["staff"] + 1)
        left, _ = change(changed, "离职", n.name, n.id)
        self.assertEqual(panorama(left, "K1")["staff"], panorama(t, "K1")["staff"])

    def test_editable_exports(self):
        pages = panoramas(self.tree)
        for subset in (pages[:1], pages):
            with ZipFile(BytesIO(ppt(self.tree, subset, covers=False))) as z:
                doc = E.fromstring(z.read("ppt/presentation.xml"))
                self.assertEqual(len(doc.find("{*}sldIdLst")), len(subset))
                slide = E.fromstring(z.read("ppt/slides/slide1.xml"))
                names = {
                    n.get("name") for n in slide.findall(".//{*}sp/{*}nvSpPr/{*}cNvPr")
                }
                self.assertTrue(all(b["id"] in names for b in pages[0]["boxes"]))
                self.assertNotIn("E", names)

    def test_single_team(self):
        t = Tree(
            [
                row("R", "", "根组织"),
                team("B", "R"),
                row("X", "B", "专员", "专员", job=True),
            ]
        )
        (p,) = panoramas(t)
        self.assertEqual(p["root"], "R")
        self.assertEqual((p["boxes"][0]["w"], p["boxes"][0]["h"]), BOX_SIZE)
