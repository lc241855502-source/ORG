import unittest
from dataclasses import replace
from io import BytesIO
from zipfile import ZipFile
from lxml import etree as E
from chart import chart, ppt
from roster import TEMPLATE, Tree, change, parse, read, workbook


class Workflow(unittest.TestCase):
    def setUp(self):
        self.t = read(TEMPLATE.read_bytes())

    def test_change_and_export(self):
        self.assertEqual(parse("示例乙离职了", self.t)[:2], ("离职", "示例乙"))
        after, r = change(self.t, "离职", "示例乙", "N0003")
        self.assertEqual(r.state, "空缺")
        filled, r = change(after, "入职", "测试甲", r.id)
        self.assertEqual(filled.by["N0003"].parent, "N0002")
        reloaded = read(workbook(filled))
        self.assertEqual(reloaded.rows, filled.rows)
        self.assertEqual(len(reloaded.log), 2)
        self.assertEqual(len(self.t.log), 0)
        with ZipFile(BytesIO(ppt(reloaded))) as z:
            self.assertIsNone(z.testzip())
            for key in z.namelist():
                if key.endswith(".xml"):
                    E.fromstring(z.read(key))
            allslides = b"".join(
                z.read(k) for k in z.namelist() if k.startswith("ppt/slides/slide")
            )
            self.assertIn("测试甲".encode(), allslides)
            self.assertNotIn("示例乙".encode(), allslides)

    def test_new_role_and_manager_exit(self):
        t, r = change(self.t, "新增", "测试乙", "N0002", "主管", "北京")
        after, _ = change(t, "离职", "示例甲", "N0002")
        self.assertEqual(r.note, "直线经理 示例甲")
        # A departing supervisor should no longer be named on their reports.
        expected = [
            replace(item, note="") if item.id == r.id else item
            for item in t.kids["N0002"]
        ]
        self.assertEqual(expected, after.kids["N0002"])
        self.assertEqual(
            set(after.by), {b["id"] for p in chart(after) for b in p["boxes"]}
        )

    def test_invalid_data(self):
        with self.assertRaises(ValueError):
            Tree(self.t.rows + [replace(self.t.rows[1], id="X", parent="X")])
        with self.assertRaises(ValueError):
            parse("示例乙明天离职", self.t)
