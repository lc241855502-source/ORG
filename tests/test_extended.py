from unittest import TestCase
from io import BytesIO
from openpyxl import load_workbook
from roster import read, workbook
from annual import read_plan, counts, normalize, EXT_HEADER
from annual_chart import annual_pages, display_tree, page_for
from changes import change
from panorama import departments


def example(roles=True):
    data = [
        EXT_HEADER,
        ["示例甲", "", "CEO室", "", "", "", "", "执行长", "甲城", "", "在职", "N1"],
        ["示例乙", "", "CEO室", "", "", "", "", "营运长", "甲城", "示例甲", "兼任", ""],
        [
            "示例丙",
            "",
            "总经理室",
            "",
            "",
            "",
            "",
            "总经理",
            "甲城",
            "示例甲",
            "在职",
            "N3",
        ],
        [
            "示例丁",
            "Z甲城",
            "总经理室",
            "销售二部",
            "SR",
            "二区",
            "甲组",
            "销售代表",
            "乙城",
            "示例丙",
            "在职",
            "N4",
        ],
        [
            "示例丁",
            "",
            "总经理室",
            "销售一部",
            "销售一部",
            "",
            "",
            "专员",
            "甲城",
            "示例丙",
            "在职",
            "N5",
        ],
        [
            "示例乙",
            "",
            "总经理室",
            "运营部",
            "",
            "",
            "",
            "营运长",
            "甲城",
            "示例甲",
            "在职",
            "N6",
        ],
    ]
    if not roles:
        data = [r[:1] + r[2:] + ["列1"] for r in data]
    return read_plan(lambda *_: iter(data), "2027年人员名册", [])


class ExtendedRoster(TestCase):
    def test_coo_status_is_hidden_only_on_group_overview(self):
        t = example()
        coo = next(n for n in t.rows if n.state == "兼任")
        overview = annual_pages(t)[0]
        front = next(b for b in overview["boxes"] if b["id"] == coo.id)
        self.assertEqual(front["style"], "job")
        self.assertEqual([line[0] for line in front["tx"]], ["示例乙", "营运长  甲城"])
        office = page_for(t, coo.parent)
        detail = next(b for b in office["boxes"] if b["id"] == coo.id)
        self.assertEqual(detail["tx"][-1][0], "兼任")
        self.assertEqual(read(workbook(t)).by[coo.id].state, "兼任")
        self.assertEqual(overview["hc"], 5)

    def test_import_order_and_roles(self):
        t = example()
        self.assertEqual(
            [r.label for r in departments(t)], ["销售二部", "销售一部", "运营部"]
        )
        self.assertEqual(
            t.paths["N4"],
            "科林集团 > CEO室 > 总经理室 > 销售二部 > SR > 二区 > 甲组 > 销售代表",
        )
        self.assertEqual(t.by["N5"].territory, "")
        pages = annual_pages(t)
        self.assertEqual(len(pages), 4)
        self.assertEqual(pages[0]["hc"], 5)
        self.assertEqual(pages[0]["staff"], 5)
        self.assertEqual(display_tree(t).kids["ORG"][0].name, "示例甲")
        for page in (pages[1], page_for(t, t.root.id)):
            box = next(b for b in page["boxes"] if b["id"] == "N4")
            self.assertEqual(
                [s[0] for s in box["tx"]], ["示例丁 Z甲城", "销售代表  乙城"]
            )
        self.assertEqual(counts(t.kids[t.kids["ORG"][0].id])["HC"], 1)

    def test_roundtrip_and_fill(self):
        for flag in (False, True):
            t = example(flag)
            raw = workbook(t)
            self.assertEqual(read(raw).rows, t.rows)
            ws = load_workbook(BytesIO(raw)).active
            self.assertEqual(ws.tables["Staff"].ref, "A1:L7")
            self.assertTrue(ws.column_dimensions["L"].hidden)
            self.assertEqual(ws["D6"].value, ws["E6"].value)
            self.assertEqual(ws["L5"].value, "N4")
            self.assertEqual(
                str(ws.data_validations.dataValidation[0].sqref), "K2:K10000"
            )
        t, _ = change(t, "离职", "示例丁", "N4")
        self.assertEqual(t.by["N4"].territory, "Z甲城")
        t, _ = change(t, "入职", "示例戊", "N4", territory="Z乙城")
        t = normalize(t)
        self.assertEqual(t.by["N4"].territory, "Z乙城")
        self.assertEqual(read(workbook(t)).rows, t.rows)
