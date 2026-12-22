"""Confirm one cancellation at a time with a synthetic roster."""

from dataclasses import replace
from unittest import TestCase

from changes import CANCEL, cancellation_targets, destinations
from chart import chart
from panorama import panorama
from roster import (
    TEMPLATE,
    Node,
    Tree,
    change,
    manager,
    parse,
    read,
    workbook,
    simple_data,
    STAFF_HEADER,
    read_simple,
)


class PositionCancellation(TestCase):
    def setUp(self):
        self.t = read(TEMPLATE.read_bytes())

    def test_language(self):
        for phrase in [
            "示例乙岗位取消",
            "取消示例乙的岗位",
            "请将示例乙的 HC 取消",
            "示例乙的编制已取消",
            "撤销示例乙的职位",
            "示例乙离职，岗位取消",
            "取消招聘专员岗位",
            "取消岗位编号：n0003",
        ]:
            with self.subTest(phrase=phrase):
                self.assertEqual(parse(phrase, self.t)[:3], (CANCEL, "示例乙", "N0003"))
        self.assertEqual(parse("取消空岗 N0004", self.t)[:3], (CANCEL, "TBH", "N0004"))
        self.assertEqual(parse("岗位取消", self.t)[:3], (CANCEL, "", ""))
        self.assertEqual(parse("示例乙离职", self.t)[0], "离职")

    def test_reject_ambiguous_or_invalid_changes(self):
        for phrase in [
            "取消示例乙离职",
            "取消入职",
            "暂不取消示例乙岗位",
            "示例乙的岗位下月取消",
            "示例乙岗位取消吗？",
            "取消示例乙、示例甲的岗位",
            "取消岗位 N0004 和 N0003",
            "取消空岗N0003",
            "取消岗位N0001",
            "示例乙岗位取消 N0004",
            "取消岗位N9999",
            "示例乙离职，示例甲岗位取消",
        ]:
            with self.subTest(phrase=phrase), self.assertRaises(ValueError):
                parse(phrase, self.t)
        for who, key in [("", "N0001"), ("示例甲", "N0003"), ("示例乙", "N9999")]:
            with self.assertRaises(ValueError):
                change(self.t, CANCEL, who, key)
        with self.assertRaises(ValueError):
            change(self.t, CANCEL, "示例乙", "N0003", text="取消岗位 N0004")

    def test_removal_and_history(self):
        original = self.t
        departed, _ = change(original, "离职", "示例乙", "N0003")
        self.assertEqual(departed.by["N0003"].state, "空缺")
        for t, name, key in [
            (original, "示例乙", "N0003"),
            (original, "TBH", "N0004"),
            (departed, "TBH", "N0003"),
            (original, "示例丙", "N0005"),
        ]:
            with self.subTest(name=name, key=key):
                text = f"取消岗位 {key}"
                after, _ = change(t, CANCEL, name, key, text=text)
                self.assertNotIn(key, after.by)
                self.assertIn(key, t.by)
                self.assertEqual(
                    after.counts["在职"],
                    t.counts["在职"] - int(t.by[key].state == "在职"),
                )
                self.assertEqual(
                    after.counts["空缺"], t.counts["空缺"] - int(name == "TBH")
                )
                restored = read(workbook(after))
                self.assertEqual((restored.rows, restored.log), (after.rows, after.log))
                self.assertEqual(restored.log[-1][1:3], [CANCEL, key])
                self.assertEqual(restored.log[-1][7], "已取消")
                for p in chart(restored) + [panorama(restored, restored.root.id)]:
                    self.assertNotIn(key, [b["id"] for b in p["boxes"]])

    def test_multiple_roles_and_matching(self):
        t, new = change(self.t, "新增", "示例乙", "N0006", "专员", "北京")
        self.assertEqual(parse("取消示例乙岗位", t)[2], "")
        self.assertEqual(len(cancellation_targets(t, "示例乙岗位取消")), 2)
        self.assertEqual(parse("财务部示例乙岗位取消", t)[2], new.id)
        t, _ = change(t, CANCEL, "示例乙", new.id, text="示例乙岗位取消")
        self.assertEqual(t.by["N0003"], self.t.by["N0003"])
        # The removed highest number stays reserved, even on subsequent Excel imports.
        t = read(workbook(t))
        _, added = change(t, "新增", "示例庚", "N0002", "助理")
        self.assertNotEqual(new.id, added.id)
        people, structure, logs = simple_data(t)
        people.append(
            ["示例庚", "人力资源部", "", "", "", "助理", "上海", "", "在职", ""]
        )
        data = {
            "人员名册": [STAFF_HEADER] + people,
            "制图结构": structure,
            "变动记录": logs,
        }
        updated = read_simple(lambda sheet, *args: iter(data[sheet]))
        self.assertNotIn(new.id, updated.by)

    def test_leadership_and_reporting(self):
        t, report = change(self.t, "新增", "示例戊", "N0002", "助理")
        t, _ = change(t, CANCEL, "示例甲", "N0002")
        self.assertEqual(t.by["N0002"].state, "组织")
        self.assertEqual(t.by[report.id].parent, "N0002")
        self.assertEqual(manager(t.by[report.id].note), "")
        self.assertEqual(read(workbook(t)).rows, t.rows)
        active = replace(self.t.by["N0003"], role="主管")
        unit = Node("", "", "", "组织", "示例组", active.id, "S", "处/组")
        t = Tree([active if r.id == active.id else r for r in self.t.rows] + [unit])
        t, report = change(t, "新增", "示例己", active.id, "专员")
        self.assertNotIn(unit.id, destinations(t, active))
        for parent in ("", active.id, unit.id, report.id):
            with self.assertRaises(ValueError):
                change(t, CANCEL, active.name, active.id, reassign_to=parent)
        after, _ = change(t, CANCEL, active.name, active.id, reassign_to="N0006")
        self.assertEqual(after.by[unit.id].parent, "N0006")
        self.assertEqual(after.by[report.id].parent, "N0006")
        self.assertEqual(manager(after.by[report.id].note), "示例丁")
        self.assertEqual(read(workbook(after)).rows, after.rows)
