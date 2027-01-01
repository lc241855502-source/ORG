"""Read annual planning rosters by their visible department paths."""

from collections import Counter, defaultdict
from dataclasses import replace
import re
from uuid import NAMESPACE_URL, uuid5

SHEET = re.compile(r"^(?:20)?(\d{2})年(?:度)?人员名册$")
ACTIVE = ("在职", "兼任待核", "多岗待核", "兼任")
OPEN = ("空缺", "人选待定")
MARK = "年度名册 "


EXT_HEADER = "姓名 角色 一级部门 二级部门 三级部门 四级部门 组别 职务 工作地 直属上级 状态 关联码".split()


def expanded(t):
    return " 四级" in t.root.note and bool(year(t))


def visible_path(t, path):
    if " CEO层级" in t.root.note and path[:2] == ["CEO室", "总经理室"]:
        return path[1:]
    return path


def year(t):
    return t.root.note[len(MARK) :].split()[0] if t.root.note.startswith(MARK) else ""


def reference(t):
    return "组别参考" in t.root.note


def counts(rows):
    rows = list(rows)
    states = Counter(r.state for r in rows if r.kind == "岗位")
    states["在职任职"] = sum(states[s] for s in ACTIVE)
    states["兼任合计"] = states["兼任"] + states["兼任待核"]
    states["HC"] = sum(
        states[s] for s in ("在职", "多岗待核", "人选待定", "空缺", "待入职", "待离职")
    )
    states["实占"] = states["在职"] + states["待离职"] + states["多岗待核"]
    states["记录"] = sum(1 for r in rows if r.kind == "岗位")
    return states


def read_plan(records, sheet, sheets):
    from roster import STAFF_HEADER, Node, Tree, clean, manager_note, nid, nextid

    it = records(sheet, 1, len(EXT_HEADER))
    header = [clean(x) for x in next(it, [])]
    wide = "四级部门" in header or "角色" in header
    if any(header.count(k) != 1 for k in STAFF_HEADER[:9]) or any(
        header.count(k) > 1 for k in ("四级部门", "角色", "关联码")
    ):
        raise ValueError(
            f"「{sheet}」请核对姓名、各级部门、组别、职务、工作地、直属上级、状态和可选的角色、关联码表头。"
        )
    match = SHEET.fullmatch(sheet)
    period = "20" + match[1] if match else "规划"
    historical = "HC核对" in sheets
    logs = list(records("变动记录", 2, 13)) if "变动记录" in sheets else []
    structure = list(records("制图结构", 2, 9)) if "制图结构" in sheets else []
    prior = {str(x[0]): x for x in structure}
    saved = prior.get("ORG")
    old_group = historical or bool(saved and "组别参考" in str(saved[5]))
    if wide:
        old_group = False
    entries = []
    for row in it:
        cells = dict(zip(header, row))
        item = [clean(cells.get(k)) for k in [*STAFF_HEADER, "四级部门", "角色"]]
        if any(item[:9]) or any(item[10:]):
            entries.append(item)
    offices = wide and {"CEO室", "总经理室"} <= {
        r[1] for r in entries if r[8] != "离职"
    }
    root = Node(
        "",
        "",
        "",
        "组织",
        "科林集团",
        "",
        "ORG",
        "集团",
        "",
        MARK
        + period
        + (" 组别参考" if old_group else "")
        + (" 四级" if wide else "")
        + (" CEO层级" if offices else ""),
    )
    # When a main post was copied, retain its key even if sorting placed
    # the secondary assignment first. A name alone is never an identity.
    copies = defaultdict(list)
    for r in entries:
        if r[9] and r[8] != "离职":
            copies[r[9]].append(r)
    original_keys = set(copies)
    if not historical:
        for group in copies.values():
            primary = [r for r in group if r[8] not in ("兼任", "兼任待核")]
            if (
                len(group) > 1
                and len(primary) == 1
                and primary[0][8] in ("在职", "")
                and len({r[0] for r in group}) == 1
            ):
                for r in group:
                    if r is not primary[0]:
                        r[9] = ""
    reserved = original_keys | set(prior) | {r[9] for r in entries if r[9]}
    num = max(
        nextid([], logs),
        max([int(k[1:]) + 1 for k in reserved if re.fullmatch(r"N\d+", k)] or [1]),
    )
    repeated = defaultdict(list)
    for r in entries:
        if r[9] and r[8] == "在职":
            repeated[(r[0], r[9])].append(r)
    rows = [root]
    orgs = {}
    used = {"ORG"}
    for index, row in enumerate(entries, 2):
        name, one, two, three, group, role, city, boss, state, key, four, territory = (
            row
        )
        if state == "离职":
            continue
        if not one:
            raise ValueError(f"「{sheet}」第 {index} 条缺少一级部门。")
        if three and not two:
            raise ValueError(f"「{sheet}」第 {index} 条已填三级部门，请补充二级部门。")
        if four and not three:
            raise ValueError(f"「{sheet}」第 {index} 条已填四级部门，请补充三级部门。")
        path = ["CEO室"] if offices and one == "总经理室" else []
        # Keep repeated labels in Excel but draw just one organizational box.
        repeated_levels = []
        for idx, part in enumerate((one, two, three, four)):
            if not part:
                continue
            if wide and path and path[-1] == part:
                repeated_levels.append(idx)
            else:
                path.append(part)
        business_level = (
            (2 if path[:2] == ["CEO室", "总经理室"] else 1)
            if offices and path[0] == "CEO室"
            else 0
        )
        if group and not old_group and group != path[-1]:
            path.append(group)
        parent = root.id
        for level, label in enumerate(path):
            if " > " in label or "|" in label:
                raise ValueError(f"请去掉部门名「{label}」中的路径分隔符。")
            token = (parent, label)
            if token not in orgs:
                uid = "D" + uuid5(NAMESPACE_URL, parent + "\n" + label).hex[:16]
                orgs[token] = uid
                used.add(uid)
                rows.append(
                    Node(
                        "",
                        "",
                        "",
                        "组织",
                        label,
                        parent,
                        uid,
                        "部门" if level == business_level else "处/组",
                    )
                )
            parent = orgs[token]
        vacant = re.fullmatch(r"TBH(?:-P)?(?:[（(](.*?)[）)])?", name, re.I)
        if vacant or (state == "空缺" and not name):
            if vacant:
                role = role or vacant[1] or ""
            name = "TBH"
            state = "空缺"
        elif not name or state == "空缺":
            raise ValueError(f"「{sheet}」第 {index} 条请核对姓名与空缺状态。")
        elif "或" in name and (state in ("", "在职", "人选待定")):
            state = "人选待定"
        elif state == "在职" and len(repeated[(name, key)]) > 1:
            if not historical:
                raise ValueError(
                    f"{key} 关联码重复。兼任请只保留一个主岗，其他行状态选「兼任」。同名不同人请清空新增行的关联码。"
                )
            # One executive assignment plus regional responsibilities. Other
            # same-source postings remain individually budgeted pending review.
            main = [r for r in repeated[(name, key)] if not r[2] and not r[3]]
            if len(main) == 1 and role == "总经理":
                if row is not main[0]:
                    state = "兼任待核"
            else:
                state = "多岗待核"
        state = state or "在职"
        if key and key in used and not historical:
            raise ValueError(f"关联码 {key} 重复，请核对新增行。")
        if not key or key in used:
            while nid(num) in used or nid(num) in reserved:
                num += 1
            key = nid(num)
            num += 1
        used.add(key)
        existing = prior.get(key)
        note = clean(existing[5]) if saved and existing else ""
        note = manager_note(note, boss, False)
        label = role or ("招聘中" if state == "空缺" else "岗位待定")
        rows.append(
            Node(
                name,
                role,
                city,
                state,
                label,
                parent,
                key,
                "岗位",
                "",
                note,
                group,
                territory,
                tuple(repeated_levels),
            )
        )
    if len(rows) == 1:
        raise ValueError(f"「{sheet}」没有可制图的岗位。")
    return Tree(rows, logs)


def plan_data(t):
    from roster import organization_paths, manager

    paths = organization_paths(t)
    people = []
    structure = []
    for n in t.rows:
        job = n.kind == "岗位"
        if job:
            path = visible_path(t, paths[n.parent])
            group = n.group
            if not reference(t) and len(path) > 1 and group == path[-1]:
                # A group may sit directly below a first or second level department.
                path = path[:-1]
            path = path.copy()
            for level in n.repeated_levels:
                path.insert(level, path[level - 1])
            limit = 4 if expanded(t) else 3
            if len(path) > limit:
                raise ValueError(f"{n.id} 超出部门层级，请核对组别。")
            fields = path + [""] * (limit - len(path))
            if expanded(t):
                fields.insert(0, n.territory)
            people.append(
                [n.name, *fields, group, n.role, n.city, manager(n.note), n.state, n.id]
            )
        structure.append(
            [
                n.id,
                n.parent,
                n.label,
                n.kind,
                n.hc,
                n.note,
                "",
                "",
                "人员" if job else "组织",
            ]
        )
    return people, structure, t.log


def normalize(t):
    """After a staff edit, remove empty paths and keep the workbook order stable."""
    if not year(t):
        return t
    from roster import Tree, organization_paths

    paths = organization_paths(t)
    group_ids = {
        n.parent
        for n in t.rows
        if n.kind == "岗位" and n.group and n.group == t.by[n.parent].label
    }
    ordered = {t.root.id: t.root}
    for n in t.rows:
        if n.kind != "岗位":
            continue
        trail = []
        key = n.parent
        while key not in ordered:
            trail.append(t.by[key])
            key = t.by[key].parent
        for p in reversed(trail):
            ordered[p.id] = p
        ordered[n.id] = replace(
            n,
            group=paths[n.parent][-1]
            if n.parent in group_ids
            or len(visible_path(t, paths[n.parent])) > (4 if expanded(t) else 3)
            else n.group,
            label=n.role or ("招聘中" if n.state == "空缺" else "岗位待定"),
        )
    return Tree(ordered.values(), t.log)


def demo_plan():
    """Exercise the same multi-sheet import as a planning workbook without real data."""
    from io import BytesIO
    from openpyxl import Workbook
    from roster import STAFF_HEADER

    book = Workbook()
    book.active.title = "人员名册"
    book.active.append(STAFF_HEADER[:9])
    book.active.append(["示例甲", "旧部门", "", "", "", "经理", "上海", "", "在职"])
    tab = book.create_sheet("27年人员名册")
    tab.append(STAFF_HEADER[:9])
    tab.append(["示例甲", "示例业务部", "", "", "", "业务总监", "上海", "", "在职"])
    tab.append(
        ["示例乙", "示例业务部", "东区", "一组", "", "工程师", "杭州", "示例甲", "在职"]
    )
    tab.append(
        ["TBH", "示例业务部", "东区", "一组", "", "工程师", "上海", "示例甲", "空缺"]
    )
    tab.append(["示例甲", "示例支持部", "", "", "", "负责人", "上海", "", "兼任"])
    tab.append(
        ["示例丙或示例丁", "示例支持部", "", "", "", "专员", "北京", "", "人选待定"]
    )
    buf = BytesIO()
    book.save(buf)
    return buf.getvalue()
