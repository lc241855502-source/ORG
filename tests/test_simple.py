"""Round-trip and edit the single visible sheet using fictitious employees."""

from io import BytesIO
from unittest import TestCase

from openpyxl import load_workbook
from roster import (
    TEMPLATE,
    STAFF_HEADER,
    LEGACY_HEADER,
    Node,
    Tree,
    organization_fields,
    department_labels,
    department,
    read,
    read_simple,
    workbook,
    simple_data,
    manager,
    parse,
    change,
)


class SimpleRoster(TestCase):
    def setUp(self):
        self.tree = read(TEMPLATE.read_bytes())
        self.people, self.structure, self.logs = simple_data(self.tree)
        self.by = {line[-1]: line for line in self.people}

    def edited(self):
        def records(sheet, start, n):
            return iter(
                {
                    "人员名册": [STAFF_HEADER] + self.people,
                    "制图结构": self.structure,
                    "变动记录": self.logs,
                }[sheet]
            )

        t = read_simple(records)
        restored = read(workbook(t))
        self.assertEqual(restored.rows, t.rows)
        self.assertEqual(restored.log, t.log)
        return t

    def test_workbook(self):
        data = workbook(self.tree)
        book = load_workbook(BytesIO(data))
        self.assertEqual(
            [s.title for s in book if s.sheet_state == "visible"], ["人员名册"]
        )
        sheet = book.active
        self.assertEqual([c.value for c in sheet[1][:9]], STAFF_HEADER[:9])
        self.assertTrue(sheet.column_dimensions["J"].hidden)
        self.assertEqual(sheet.freeze_panes, "A2")
        self.assertIn("OrgChoices", book.defined_names)
        self.assertEqual(
            {str(d.sqref) for d in sheet.data_validations.dataValidation},
            {f"{k}2:{k}10000" for k in "BCDEI"},
        )
        self.assertEqual(
            next(iter(sheet.tables.values())).ref, f"A1:J{len(self.people) + 1}"
        )
        book.close()
        self.assertEqual(read(data).rows, self.tree.rows)

    def test_sort_and_duplicates(self):
        self.people.reverse()
        self.assertEqual(self.edited().rows, self.tree.rows)
        self.by["N0003"][0] = self.by["N0005"][0]
        self.by["N0003"][6] = "杭州"
        t = self.edited()
        self.assertEqual(t.by["N0003"].city, "杭州")
        self.assertEqual(t.by["N0005"], self.tree.by["N0005"])

    def test_add_move_leave(self):
        self.people.append(
            ["示例己", "人力资源部", "", "", "", "专员", "上海", "", "在职", ""]
        )
        self.by["N0003"][1] = "财务部"
        t = self.edited()
        self.assertEqual(t.by["N0003"].parent, "N0006")
        self.assertEqual(t.by["N0007"].parent, "N0002")
        self.assertEqual(manager(t.by["N0007"].note), "示例甲")
        self.by["N0003"][8] = "离职"
        self.by["N0002"][8] = "离职"
        t = self.edited()
        self.assertNotIn("N0003", t.by)
        self.assertEqual(t.by["N0002"].state, "组织")
        self.assertEqual(t.by["N0007"].parent, "N0002")
        self.assertEqual(len(t.log), len(self.tree.log) + 2)

    def test_guard_keys(self):
        self.people.append(self.people[0])
        with self.assertRaisesRegex(ValueError, "关联码"):
            self.edited()
        self.people = self.people[1:-1]
        with self.assertRaisesRegex(ValueError, "缺少人员行"):
            self.edited()

    def test_legacy_six_columns(self):
        labels = department_labels(self.tree)
        old_rows = [
            [r[0], labels[department(self.tree, self.tree.by[r[-1]])], *r[5:]]
            for r in self.people
        ]
        data = {
            "人员名册": [LEGACY_HEADER] + old_rows,
            "制图结构": [r[:10] for r in self.structure],
            "变动记录": self.logs,
        }
        restored = read_simple(lambda sheet, start, n: iter(data[sheet]))
        self.assertEqual(restored.rows, self.tree.rows)
        self.assertEqual(read(workbook(restored)).rows, self.tree.rows)

    def test_add_group_and_move(self):
        self.by["N0003"][4] = "招聘组"
        self.people.append(
            [
                "示例戊",
                "人力资源部",
                "",
                "",
                "招聘组",
                "助理",
                "杭州",
                "示例乙",
                "在职",
                "",
            ]
        )
        updated = self.edited()
        group = updated.by[updated.by["N0003"].parent]
        self.assertEqual(
            (group.label, group.kind, group.parent), ("招聘组", "处/组", "N0002")
        )
        self.assertEqual(len(updated.kids[group.id]), 2)
        self.assertEqual(
            organization_fields(updated)[group.id], ("人力资源部", "", "", "招聘组")
        )
        self.by["N0003"][2] = "无效上级"
        with self.assertRaisesRegex(ValueError, "无法匹配"):
            self.edited()

    def test_nested_teams(self):
        rows = [
            Node("", "", "", "组织", name, str(i - 1) if i else "", str(i), "部门")
            for i, name in enumerate(
                ["公司", "总部", "示例工厂", "生产部", "组装组", "一班"]
            )
        ]
        rows.append(
            Node("示例甲", "技术员", "上海", "在职", "技术员", "5", "6", "岗位")
        )
        t = Tree(rows)
        self.assertEqual(
            organization_fields(t)["4"], ("总部", "示例工厂", "生产部", "组装组")
        )
        self.assertEqual(
            simple_data(t)[0][0][1:5], ["总部", "示例工厂", "生产部", "组装组 / 一班"]
        )
        self.assertEqual(read(workbook(t)).rows, t.rows)
        data = load_workbook(BytesIO(workbook(t)))
        self.assertEqual(data.defined_names["OrgE_1"].attr_text, "'制图结构'!$M$2:$M$3")
        data.close()

    def test_text_entry_prefers_specific_group(self):
        t = Tree(
            self.tree.rows
            + [
                Node(
                    "示例庚", "主管", "上海", "在职", "组装组", "N0002", "T1", "处/组"
                ),
                Node("", "", "", "组织", "组装组", "N0006", "T2", "处/组"),
            ]
        )
        self.assertEqual(parse("新增示例辛，部门组装组，岗位专员", t)[3], "")
        _, person, _, target, job, city = parse(
            "新增示例辛，部门人力资源部组装组，岗位专员，地点上海", t
        )
        self.assertEqual(target, "T1")
        updated, r = change(t, "新增", person, target, job, city)
        line = next(x for x in simple_data(updated)[0] if x[-1] == r.id)
        self.assertEqual(
            line[:9],
            [
                "示例辛",
                "人力资源部",
                "",
                "",
                "组装组",
                "专员",
                "上海",
                "示例庚",
                "在职",
            ],
        )
