"""Round-trip and edit the single visible sheet using fictitious employees."""

from io import BytesIO
from unittest import TestCase

from openpyxl import load_workbook
from roster import (
    TEMPLATE,
    STAFF_HEADER,
    read,
    read_simple,
    workbook,
    simple_data,
    manager,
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
        self.assertEqual([c.value for c in sheet[1][:6]], STAFF_HEADER[:6])
        self.assertTrue(sheet.column_dimensions["G"].hidden)
        self.assertEqual(sheet.freeze_panes, "A2")
        self.assertIn("OrgChoices", book.defined_names)
        self.assertEqual(
            {str(d.sqref) for d in sheet.data_validations.dataValidation},
            {"B2:B10000", "F2:F10000"},
        )
        self.assertEqual(
            next(iter(sheet.tables.values())).ref, f"A1:G{len(self.people) + 1}"
        )
        book.close()
        self.assertEqual(read(data).rows, self.tree.rows)

    def test_sort_and_duplicates(self):
        self.people.reverse()
        self.assertEqual(self.edited().rows, self.tree.rows)
        self.by["N0003"][0] = self.by["N0005"][0]
        self.by["N0003"][3] = "杭州"
        t = self.edited()
        self.assertEqual(t.by["N0003"].city, "杭州")
        self.assertEqual(t.by["N0005"], self.tree.by["N0005"])

    def test_add_move_leave(self):
        self.people.append(["示例己", "人力资源部", "专员", "上海", "", "在职", ""])
        self.by["N0003"][1] = "财务部"
        t = self.edited()
        self.assertEqual(t.by["N0003"].parent, "N0006")
        self.assertEqual(t.by["N0007"].parent, "N0002")
        self.assertEqual(manager(t.by["N0007"].note), "示例甲")
        self.by["N0003"][5] = "离职"
        self.by["N0002"][5] = "离职"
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
