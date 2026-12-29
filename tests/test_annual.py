from io import BytesIO
import unittest

from openpyxl import Workbook, load_workbook

from annual import counts, demo_plan, normalize, read_plan, year
from annual_chart import annual_pages, display_tree
from changes import CANCEL, change
from roster import STAFF_HEADER, read, workbook


def fixture():
    data = [
        ["示例甲", "总部", "", "", "旧组", "总经理", "", "", "在职", "N0001"],
        ["示例乙", "总部", "", "", "", "总经理助理", "", "示例甲", "在职", "N0002"],
        ["示例甲", "业务部", "一处", "", "", "总经理", "", "", "在职", "N0001"],
        ["示例乙", "业务部", "一处", "一区", "", "专员", "", "", "在职", "N0003"],
        ["TBH（专员）", "业务部", "一处", "一区", "", "", "", "", ""],
        ["示例丙或示例丁", "业务部", "", "", "", "", "", "", ""],
        ["示例戊", "业务部", "二处", "", "", "主管", "", "", "在职", "N0005"],
        ["示例戊", "业务部", "三处", "", "", "主管", "", "", "在职", "N0005"],
    ]
    return read_plan(lambda *_: iter([STAFF_HEADER] + data), "27年人员名册", ["HC核对"])


def raw(wb):
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


class AnnualTest(unittest.TestCase):
    def test_reference_and_distinct_slots(self):
        t = fixture()
        self.assertEqual(year(t), "2027")
        self.assertEqual(read(workbook(t)).rows, t.rows)
        totals = counts(t.rows)
        self.assertEqual(
            [
                totals[k]
                for k in ("记录", "HC", "多岗待核", "兼任待核", "空缺", "人选待定")
            ],
            [8, 7, 2, 1, 1, 1],
        )
        self.assertEqual(len(annual_pages(t)), 3)
        view = display_tree(t)
        self.assertEqual(view.leads[view.by["N0002"].parent], "N0001")
        self.assertNotIn("旧组", t.paths["N0001"])
        self.assertEqual(t.by["N0001"].group, "旧组")
        self.assertEqual(next(r.role for r in t.rows if r.state == "空缺"), "专员")

    def test_annual_demo(self):
        t = read(demo_plan())
        self.assertEqual(year(t), "2027")
        self.assertEqual(len(annual_pages(t)), 3)
        self.assertEqual(counts(t.rows)["HC"], 4)
        self.assertEqual(read(workbook(t)).rows, t.rows)

    def test_latest_and_change_path(self):
        wb = load_workbook(BytesIO(workbook(fixture())))
        wb.create_sheet("人员名册", 0)
        wb.create_sheet("26年人员名册")
        tab = wb["2027年人员名册"]
        tab["B5"], tab["C5"], tab["D5"] = "新部门", "新处", "新组"
        t = read(raw(wb))
        self.assertIn("新部门 > 新处 > 新组", t.paths["N0003"])
        self.assertEqual(read(workbook(t)).rows, t.rows)

    def test_single_sheet_group_and_new_hire(self):
        wb = Workbook()
        sheet = wb.active
        sheet.append(STAFF_HEADER[:9])
        for i, path in enumerate(
            [["甲部", "", ""], ["甲部", "乙处", ""], ["甲部", "乙处", "丙区"]]
        ):
            sheet.append([f"员工{i}", *path, "一组", "专员", "", "", "在职"])
        t = read(raw(wb))
        self.assertEqual(read(workbook(t)).rows, t.rows)
        t, _ = change(t, "新增", "员工三", t.rows[-1].parent, "专员")
        t = normalize(t)
        self.assertEqual(read(workbook(t)).rows, t.rows)
        self.assertEqual(counts(t.rows)["HC"], 4)

    def test_remove_last_member_and_cancel_recruitment(self):
        t = fixture()
        t, _ = change(t, CANCEL, "示例戊", "N0005")
        t = normalize(t)
        self.assertFalse(any(r.label == "二处" for r in t.rows))
        key = next(r.id for r in t.rows if r.name == "TBH")
        t, _ = change(t, CANCEL, "TBH", key)
        t = normalize(t)
        self.assertEqual(counts(t.rows)["HC"], 5)
        self.assertEqual(read(workbook(t)).rows, t.rows)

    def test_staffing_in_all_views(self):
        from annual_chart import details, page_for

        t = read(demo_plan())
        pages = annual_pages(t)
        for p in pages + details(t) + [page_for(t, t.root.id)]:
            for box in p["boxes"]:
                node = t.by[box["id"]]
                if node.kind != "岗位":
                    label = box["tx"][-1][0] if p != pages[0] else box["tx"][1][0]
                    self.assertRegex(label, r"^\d+人 · \d+ HC$")
                    if node.label == "东区":
                        self.assertEqual(label, "1人 · 2 HC")
                    if node.label == "示例支持部":
                        self.assertEqual(label, "0人 · 1 HC")
        self.assertEqual((pages[0]["staff"], pages[0]["hc"]), (2, 4))

    def test_main_and_copied_assignment_after_sort(self):
        rows = [
            STAFF_HEADER,
            ["甲", "一部", "", "", "", "总经理", "", "", "兼任", "N0010"],
            ["甲", "二部", "", "", "", "总经理", "", "", "在职", "N0010"],
            ["甲", "三部", "", "", "", "工程师", "", "", "在职", "N0011"],
        ]
        t = read_plan(lambda *_: iter(rows), "27年人员名册", [])
        self.assertEqual(t.by["N0010"].state, "在职")
        self.assertEqual(counts(t.rows)["实占"], 2)
        self.assertEqual(read(workbook(t)).rows, t.rows)
        rows[1][8] = "在职"
        with self.assertRaisesRegex(ValueError, "关联码重复"):
            read_plan(lambda *_: iter(rows), "27年人员名册", [])
