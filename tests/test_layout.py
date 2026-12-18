"""Regression checks with a synthetic office and regional sales network."""

from io import BytesIO
from zipfile import ZipFile
from unittest import TestCase
from lxml import etree as E
from chart import chart, plan, ppt
from roster import Node, Tree


def row(key, parent, label, role="", note="", job=False):
    return Node(
        "示例" + key if role else "",
        role,
        "",
        "在职" if role else "组织",
        label,
        parent,
        key,
        "岗位" if job else "部门",
        "",
        note,
    )


class Layout(TestCase):
    def setUp(self):
        rows = [
            row("R", "", "集团"),
            row("G", "R", "总经理室", "总经理"),
            row("O", "R", "独立办公室"),
            row("A", "G", "助理", "总经理助理", job=True),
            row("B", "G", "拓展", "总监", "职责：业务拓展、培训、设备", True),
            row("E", "B", "设备组"),
            row("S", "G", "营销部", "总监"),
        ]
        for k in range(13):
            group = "X" + str(k)
            rows.append(row(group, "S", f"示例{k}区", "经理" if k % 2 else ""))
            rows.extend(
                row(f"M{k}_{i}", group, "专员", "专员", job=True)
                for i in range(1 + k % 8)
            )
        self.t = Tree(rows)

    def test_scope_and_reporting(self):
        pages = chart(self.t)
        self.assertEqual(sum(p["root"] == "G" for p in pages), 1)
        office = next(p for p in pages if p["root"] == "G")
        boxes = {b["id"]: b for b in office["boxes"]}
        self.assertNotIn("O", boxes)
        self.assertTrue(all(x.id in boxes for x in self.t.kids["S"]))
        self.assertEqual(boxes["A"]["style"], "assistant")
        self.assertLess(boxes["A"]["y"], boxes["S"]["y"])
        self.assertEqual(
            {x["tx"][0][0] for x in office["labels"]}, {"业务拓展", "培训"}
        )
        self.assertEqual(
            len(
                {
                    (b["w"], b["h"])
                    for p in pages
                    if p["root"] == "S"
                    for b in p["boxes"]
                    if b["id"].startswith("X")
                }
            ),
            1,
        )
        with ZipFile(BytesIO(ppt(self.t, pages))) as archive:
            for k in archive.namelist():
                if k.startswith("ppt/slides/slide") and k.endswith(".xml"):
                    text = " ".join(E.fromstring(archive.read(k)).itertext())
                    self.assertNotRegex(text, r"第\s*\d+\s*页|\d+\s*/\s*\d+")

    def test_completeness(self):
        for t in [
            self.t,
            Tree(
                [row("R", "", "公司")]
                + [row("X" + str(i), "R", "职员", "职员", job=True) for i in range(59)]
            ),
        ]:
            edges = set()
            for root, groups, _ in plan(t):
                for r, subs in groups:
                    edges.add((root.id, r.id))
                    edges.update((r.id, s.id) for s in subs)
            self.assertEqual(edges, {(n.parent, n.id) for n in t.rows if n.parent})
            for p in chart(t):
                boxes = p["boxes"] + p["labels"]
                for j, b in enumerate(boxes):
                    x, y = b["x"], b["y"]
                    right, base = x + b["w"], y + b["h"]
                    self.assertTrue(0 <= x < right <= 960 and 0 <= y < base <= 482)
                    for a in boxes[:j]:
                        self.assertTrue(
                            a["x"] >= right
                            or a["y"] >= base
                            or a["x"] + a["w"] <= x
                            or a["y"] + a["h"] <= y
                        )

    def test_one_size_for_all_levels(self):
        from chart import BOX_SIZE

        for extra in (0, 5):
            t = Tree(
                self.t.rows + [row(f"D{i}", "G", f"附加部门{i}") for i in range(extra)]
            )
            for page in chart(t):
                sizes = {(b["w"], b["h"]) for b in page["boxes"] + page["labels"]}
                self.assertEqual(len(sizes), 1)
                w, h = sizes.pop()
                if extra and page["root"] == "G":
                    self.assertLess(w, BOX_SIZE[0])
                    self.assertLess(h, BOX_SIZE[1])
                else:
                    self.assertEqual((w, h), BOX_SIZE)
