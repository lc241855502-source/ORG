"""名册导入、层级检查、变动和工作簿模板填充。"""

import re
from collections import Counter, defaultdict
from dataclasses import astuple, dataclass, replace
from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as E
from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
TEMPLATE = BASE / "assets" / "example.xlsx"
HEADER = "姓名 职务 地点 状态 节点名称 上级编号 编号 类型 参考编制 备注".split()
VAC = ("TBH", "TBH-P")


def clean(v):
    return "" if v is None else str(v).strip()


@dataclass(frozen=True)
class Node:
    name: str
    role: str
    city: str
    state: str
    label: str
    parent: str
    id: str
    kind: str
    hc: object = ""
    note: str = ""

    def asrow(self):
        return dict(zip(HEADER, astuple(self)))


def nid(i):
    return f"N{i:04d}"


def nextid(items):
    return (
        max((int(x.id[1:]) for x in items if re.fullmatch(r"N\d+", x.id)), default=0)
        + 1
    )


class Tree:
    def __init__(self, rows, log=None):
        self.rows = list(rows)
        self.log = list(log or [])
        self.by = {}
        self.kids = defaultdict(list)
        for r in self.rows:
            if not r.label or not re.fullmatch("[A-Za-z0-9_-]{1,32}", r.id):
                raise ValueError(f"{r.id} 请检查节点名称与编号。")
            if r.id in self.by:
                raise ValueError(f"编号 {r.id} 重复。新增行可把编号留空。")
            if r.kind not in ["集团", "事业部", "部门", "处/组", "岗位"]:
                raise ValueError(f"{r.id} 类型无效，请用下拉列表选择。")
            if any(
                c in str(v) for v in astuple(r) for c in ["\r", "\n"] if v != r.note
            ):
                raise ValueError(f"{r.id} 除备注外请勿在单元格内换行。")
            if r.state not in ["组织", "在职", "待离职", "待入职", "空缺"]:
                raise ValueError(f"{r.id} 状态无效。离职请登记为空缺。")
            if r.state == "组织" and (r.name or r.kind == "岗位"):
                raise ValueError(f"{r.id} 仅无姓名的组织行可以使用「组织」。")
            if r.state == "空缺" and r.name not in VAC:
                raise ValueError(f"{r.id} 空缺的姓名应为 TBH 或 TBH-P。")
            if r.state not in ["组织", "空缺"] and (not r.name or r.name in VAC):
                raise ValueError(f"{r.id} 请检查姓名和状态。")
            if (
                max(len(r.name), len(r.label), len(r.role), len(r.city), len(str(r.hc)))
                > 40
            ):
                raise ValueError(
                    f"{r.id} 名称、职务、地点或编制过长，请将说明放到备注。"
                )
            self.by[r.id] = r
            self.kids[r.parent].append(r)
        if len(self.kids[""]) != 1:
            raise ValueError("应恰好有一个根节点，只有它的上级编号可以留空。")
        self.root = self.kids[""][0]
        self.paths = {}
        for r in self.rows:
            x = r
            chain = []
            while True:
                if x.id in chain:
                    raise ValueError(f"{r.id} 上级编号形成循环，请核对 {x.id}。")
                chain.append(x.id)
                if not x.parent:
                    break
                if x.parent not in self.by:
                    raise ValueError(f"{x.id} 的上级 {x.parent} 不存在。")
                x = self.by[x.parent]
            self.paths[r.id] = " > ".join(self.by[k].label for k in chain[::-1])
        self.counts = Counter(r.state for r in self.rows)


def read(data):
    stream = BytesIO(data)
    with ZipFile(stream) as z:
        if sum(x.file_size for x in z.infolist()) > 80_000_000:
            raise ValueError("表格解压后超过 80 MB，请仅上传名册。")
    book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)

    def records(sheet, start, n):
        for line in book[sheet].iter_rows(min_row=start, max_col=n, values_only=True):
            if any(clean(c) for c in line):
                yield [c if c is not None else "" for c in line]

    if "人员名册" in book:
        try:
            if not {"制图结构", "变动记录"} <= set(book.sheetnames):
                raise ValueError("请上传完整的人员名册，保留隐藏的制图结构和变动记录。")
            return read_simple(records)
        finally:
            book.close()

    logs = []
    if "组织名册" in book:
        vals = records("组织名册", 1, 10)
        if next(vals, []) != HEADER:
            raise ValueError("请保留简表前十列的表头和顺序。")
        rows = [
            Node(*(v if i == 8 else clean(v) for i, v in enumerate(line)))
            for line in vals
        ]
        num = nextid(rows)
        for i, r in enumerate(rows):
            if not r.id:
                rows[i] = replace(r, id=nid(num))
                num += 1
            if r.state == "空缺" and not r.name:
                rows[i] = replace(rows[i], name="TBH")
        if "变动记录" in book:
            logs = list(records("变动记录", 2, 13))
    elif "组织架构表" in book:
        vals = list(records("组织架构表", 3, 12))

        def parts(r):
            return tuple(x.strip() for x in str(r[0]).split(">"))

        ids = {parts(r): nid(i) for i, r in enumerate(vals, 1)}
        if len(ids) != len(vals):
            raise ValueError("组织路径重复。")
        rows = []
        for r in vals:
            p = parts(r)
            if len(p) > 1 and p[:-1] not in ids:
                raise ValueError(f"{r[0]} 缺上级。")
            state = clean(r[10]).replace("空缺(TBH)", "空缺")
            if not r[2] and state in ("在职", "") and r[4] != "岗位":
                state = "组织"
            rows.append(
                Node(
                    clean(r[2]) or ("TBH" if state == "空缺" else ""),
                    clean(r[3]),
                    clean(r[9]),
                    state,
                    p[-1],
                    ids.get(p[:-1], ""),
                    ids[p],
                    clean(r[4]),
                    r[8],
                    clean(r[11]),
                )
            )
    else:
        raise ValueError(
            "请使用「人员名册」、旧版「组织名册」或原路径版「组织架构表」。"
        )
    book.close()
    return Tree(rows, logs)


# The nine visible fields are the only day-to-day inputs. A hidden stable key
# follows each table row through Excel sorts. Structure is keyed, never positional.
LEGACY_HEADER = "姓名 部门或组 职务 工作地 直属上级 状态 关联码".split()
STAFF_HEADER = (
    "姓名 一级部门 二级部门 三级部门 组别 职务 工作地 直属上级 状态 关联码".split()
)


def department(t, r):
    while r.kind == "岗位" and r.parent:
        r = t.by[r.parent]
    return r.id


def organization_paths(t):
    paths = {}
    for r in t.rows:
        if r.kind == "岗位" and r.parent:
            continue
        names = [r.label]
        at = r
        while at.parent and at.parent != t.root.id:
            at = t.by[at.parent]
            if at.kind != "岗位":
                names.append(at.label)
        paths[r.id] = list(reversed(names))
    return paths


def department_labels(t):
    """Labels used by the legacy six-column workbook."""
    paths = organization_paths(t)
    choices = {key: " / ".join(path[-2:]) for key, path in paths.items()}
    counts = Counter(choices.values())
    for key, label in choices.items():
        if counts[label] > 1:
            choices[key] = " / ".join(paths[key]) + " (" + key + ")"
    return choices


def organization_fields(t):
    """Omit job titles, keep the top three tiers and retain every deeper tier in E."""
    result = {}
    for key, parts in organization_paths(t).items():
        if len(parts) > 3:
            fields = parts[:3] + [" / ".join(parts[3:])]
        elif len(parts) > 1 and parts[-1].endswith("组"):
            fields = parts[:-1] + [""] * (4 - len(parts)) + [parts[-1]]
        else:
            fields = parts + [""] * (4 - len(parts))
        result[key] = tuple(fields)
    # Preserve distinct paths when separate managers have identically named units.
    counts = Counter(result.values())
    for key, row in result.items():
        if counts[row] > 1:
            last = max(i for i, x in enumerate(row) if x)
            result[key] = row[:last] + (f"{row[last]} ({key})",) + row[last + 1 :]
    return result


def dropdowns(options):
    """Build Excel name references and choices keyed by the full parent path."""
    columns = [[] for _ in range(7)]
    names = {"OrgBlank": "$Q$2"}
    for j, letter in enumerate("BCDE"):
        by_parent = defaultdict(set)
        for path in options.values():
            if path[j]:
                by_parent["|".join(path[:j])].add(path[j])
        col = "JKLM"[j]
        for i, (parent, values) in enumerate(sorted(by_parent.items()), 1):
            start = len(columns[j]) + 2
            columns[j].extend(sorted(values))
            key = f"Org{letter}_{i}" if j else "OrgChoices"
            names[key] = f"${col}${start}:${col}${len(columns[j]) + 1}"
            if j:
                columns[j + 3].append(parent)
        if j:
            pc = "NOP"[j - 1]
            names[f"Parents{letter}"] = f"${pc}$2:${pc}${max(2, len(by_parent) + 1)}"
    return columns, names


def manager(note):
    match = re.match(r"^(?:直线经理|直接汇报)\s*([^。]+)", note)
    return match[1].strip() if match else ""


def manager_note(note, person, different):
    if manager(note) == person:
        return note
    tail = re.sub(r"^(?:(?:直线经理|直接汇报)[^。]*|系统未填直线经理)。?", "", note)
    prefix = ("直接汇报" if different else "直线经理 ") + person if person else ""
    return "。".join(filter(None, [prefix, tail]))


def simple_data(t):
    options = organization_fields(t)
    columns, _ = dropdowns(options)
    people = []
    structure = []
    for i, r in enumerate(t.rows):
        org = r.state == "组织"
        if not org:
            people.append(
                [
                    r.name,
                    *options[department(t, r)],
                    r.role,
                    r.city,
                    manager(r.note),
                    r.state,
                    r.id,
                ]
            )
        marker = (
            "组织"
            if org
            else ("随职务" if r.kind == "岗位" and r.label == r.role else "人员")
        )
        structure.append(
            [
                r.id,
                r.parent,
                r.label,
                r.kind,
                r.hc,
                r.note,
                r.role if org else "",
                r.city if org else "",
                marker,
                *(col[i] if i < len(col) else "" for col in columns),
            ]
        )
    return people, structure, t.log


def read_simple(records):
    vals = records("人员名册", 1, len(STAFF_HEADER))
    header = next(vals, [])
    legacy = header[:7] == LEGACY_HEADER
    if not legacy and header != STAFF_HEADER:
        raise ValueError("请保留人员名册的九列表头和隐藏的关联码。")
    logs = list(records("变动记录", 2, 13))
    structure = []
    visible = set()
    follow = set()
    for line in records("制图结构", 2, 10):
        key, parent, label, kind, hc, note, role, city, marker = line[:9]
        if not key or marker not in ("组织", "随职务", "人员"):
            raise ValueError("制图结构缺少有效编号或标记，请重新下载名册。")
        if marker != "组织":
            visible.add(key)
        if marker == "随职务":
            follow.add(key)
        structure.append(
            Node(
                "TBH" if marker != "组织" else "",
                clean(role),
                clean(city),
                "空缺" if marker != "组织" else "组织",
                clean(label),
                clean(parent),
                clean(key),
                clean(kind),
                hc,
                clean(note),
            )
        )
    base = Tree(structure)
    options = department_labels(base) if legacy else organization_fields(base)
    lookup = {v: k for k, v in options.items()}
    short = defaultdict(list)
    for k in options:
        short[base.by[k].label].append(k)
    entries = {}
    new = []
    group_counter = nextid(structure)
    added_groups = []
    for i, values in enumerate(vals, 2):
        if legacy:
            name, unit, role, city, boss, state, key = map(clean, values[:7])
        else:
            name, one, two, three, group, role, city, boss, state, key = map(
                clean, values
            )
            unit = (one, two, three, group)

        state = state or "在职"
        if key:
            if key not in visible or key in entries:
                raise ValueError(
                    f"第 {i} 行的关联码已重复或不属于此表。新增人员请在表尾填写可见列，不要复制整行。"
                )
        if not name and state != "空缺":
            raise ValueError(f"第 {i} 行缺姓名。离职请保留姓名并选择「离职」。")
        if unit in lookup:
            dept = lookup[unit]
        elif legacy and len(short[unit]) == 1:
            dept = short[unit][0]
        elif (
            not legacy
            and group.endswith("组")
            and " / " not in group
            and (one, two, three, "") in lookup
            and state != "离职"
        ):
            parent = lookup[(one, two, three, "")]
            if any(c.label == group for c in base.kids[parent]):
                raise ValueError(f"第 {i} 行的组别与已有组织重名，请按下拉列表选择。")
            dept = nid(group_counter)
            group_counter += 1
            lookup[unit] = dept
            added_groups.append(Node("", "", "", "组织", group, parent, dept, "处/组"))
        else:
            path = unit if legacy else " / ".join(x for x in unit if x)
            raise ValueError(
                f"第 {i} 行「{path}」无法匹配。请从左到右选择所属部门，清空不适用的层级。"
            )
        if not key and state == "空缺" and name not in VAC:
            name = "TBH"
        item = (name or "TBH", dept, role, city, boss, state)
        if key:
            entries[key] = item
        elif state == "离职" or not role:
            raise ValueError(f"第 {i} 行是新增记录，请填写职务并选择有效的任职状态。")
        else:
            new.append(item)
    if visible - entries.keys():
        raise ValueError(
            "名册缺少人员行。请保留原行并把状态改为「离职」，不要删除关联码。"
        )

    if added_groups:
        structure.extend(added_groups)
        base = Tree(structure)

    def nearest(key):
        while key:
            if key in entries and entries[key][5] not in ("离职", "空缺"):
                return entries[key][0]
            key = base.by[key].parent
        return ""

    rows = []
    for r in structure:
        if r.id not in entries:
            rows.append(r)
            continue
        name, dep, role, city, boss, state = entries[r.id]
        if state == "离职":
            logs.append(
                [
                    datetime.now(timezone(timedelta(hours=8))).strftime(
                        "%Y-%m-%d %H:%M:%S"
                    ),
                    "离职",
                    r.id,
                    r.label,
                    name,
                    "",
                    "",
                    "已离职",
                    role,
                    "",
                    city,
                    "",
                    "人员名册中标记离职",
                ]
            )
            if r.kind != "岗位" or base.kids[r.id] or not r.parent:
                rows.append(
                    replace(
                        r,
                        name="",
                        kind="处/组" if r.kind == "岗位" else r.kind,
                        state="组织",
                        note="",
                        role="",
                        city="",
                    )
                )
            continue
        moved = dep != department(base, r)
        if moved and (r.kind != "岗位" or base.kids[r.id]):
            raise ValueError(
                f"{name} 的岗位关联部门或下属。请保留原组织，在原行登记离职或接任者，并在末行录入新的任职。"
            )
        parent = dep if moved else r.parent
        if state == "空缺" and name not in VAC:
            name = "TBH"
        if moved and boss == manager(r.note):
            boss = nearest(parent)
        note = manager_note("" if moved else r.note, boss, boss != nearest(parent))
        label = role if role and (r.id in follow or moved) else r.label
        rows.append(
            replace(
                r,
                name=name,
                role=role,
                city=city,
                state=state,
                note=note,
                parent=parent,
                label=label,
            )
        )
    counter = nextid(structure)
    for name, dep, role, city, boss, state in new:
        boss = boss or nearest(dep)
        rows.append(
            Node(
                name,
                role,
                city,
                state,
                role,
                dep,
                nid(counter),
                "岗位",
                "",
                manager_note("", boss, boss != nearest(dep)),
            )
        )
        counter += 1
    exits = {
        key: v[0]
        for key, v in entries.items()
        if v[5] in ("离职", "空缺") and v[0] not in VAC
    }
    return Tree(clear_departures(rows, exits), logs)


def clear_departures(rows, exits):
    """Clear acting assignments by ID and unambiguous references to departed managers."""
    if not exits:
        return rows
    gone = set(exits.values()) - {r.name for r in rows}
    result = []
    for r in rows:
        acting = re.search(r"兼代人主职编号\s*([A-Za-z0-9_-]+)", r.note)
        if r.state == "组织" and acting and acting[1] in exits:
            r = replace(r, role="", note="")
        if manager(r.note) in gone:
            r = replace(r, note=manager_note(r.note, "", False))
        result.append(r)
    return result


def workbook(t):
    """Fill the bundled presentation-ready table and the hidden structural index."""
    from copy import deepcopy

    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    data = simple_data(t)
    last = max(2, len(data[0]) + 1)
    _, ranges = dropdowns(organization_fields(t))
    buf = BytesIO()
    with (
        ZipFile(BASE / "assets" / "staff-template.xlsx") as seed,
        ZipFile(buf, "w", ZIP_DEFLATED) as dst,
    ):
        for path in seed.namelist():
            body = seed.read(path)
            if path == "xl/workbook.xml":
                doc = E.fromstring(body)
                for sheet in doc.find(ns + "sheets")[1:]:
                    sheet.set("state", "hidden")
                names = E.SubElement(doc, ns + "definedNames")
                for key, ref in ranges.items():
                    E.SubElement(
                        names, ns + "definedName", name=key
                    ).text = f"'制图结构'!{ref}"
            elif path == "xl/tables/table1.xml":
                doc = E.fromstring(body)
                for tag in (doc, doc.find(ns + "autoFilter")):
                    tag.set("ref", f"A1:J{last}")
            elif path.startswith("xl/worksheets/sheet") and path.endswith(".xml"):
                idx = int(path[-5]) - 1
                doc = E.fromstring(body)
                grid = doc.find(ns + "sheetData")
                models = list(grid)[1:]
                for row in models:
                    grid.remove(row)
                if idx == 0:
                    doc.find(ns + "cols")[-1].set("hidden", "1")
                    for rule in doc.find(ns + "dataValidations"):
                        rule.set("showInputMessage", "1")
                        rule.set("showErrorMessage", "1")
                        rule.set("allowBlank", "1")
                        rule.set("promptTitle", "维护提示")
                        col = rule.get("sqref")[0]
                        rule.set(
                            "prompt",
                            {
                                "B": "从左到右选择组织层级。调岗后请清空不适用的下级部门和组别。",
                                "C": "先选一级部门。没有二级部门时留空。",
                                "D": "先选二级部门。部门直属的小组可直接在组别列选择。",
                                "E": "没有组别时留空。新组可直接输入以「组」结尾的名称，导入时核对。",
                                "I": "离职保留原行并选择「离职」。需要保留岗位时选「空缺」。",
                            }[col],
                        )
                        if col == "E":
                            rule.set("errorStyle", "warning")
                            rule.set("errorTitle", "新组别")
                            rule.set(
                                "error",
                                "请核对上级部门。若确需新增以「组」结尾的组别，请确认继续。",
                            )
                for i, vals in enumerate(data[idx], 2):
                    row = deepcopy(models[(i - 2) % 2 if idx == 0 else 0])
                    row.set("r", str(i))
                    for j, (cell, v) in enumerate(zip(row, vals)):
                        if not idx and j == 8 and v != "在职":
                            cell.set("s", models[3 if v == "待入职" else 2][j].get("s"))
                        cell.set("r", chr(65 + j) + str(i))
                        for elm in list(cell):
                            cell.remove(elm)
                        cell.attrib.pop("t", None)
                        if clean(v):
                            if isinstance(v, (int, float)):
                                E.SubElement(cell, ns + "v").text = str(v)
                            else:
                                cell.set("t", "inlineStr")
                                E.SubElement(
                                    E.SubElement(cell, ns + "is"), ns + "t"
                                ).text = clean(v)
                    grid.append(row)
            else:
                dst.writestr(path, body)
                continue
            dst.writestr(path, E.tostring(doc, encoding="UTF-8", xml_declaration=True))
    return buf.getvalue()


def parse(text, t):
    """只解析单一、明确的入离职语句，其他情况由表单补足。"""
    s = text.strip().strip("。！!")
    if re.search(
        r"待入职|待离职|暂|取消|不|没|计划|将|拟|下周|明天|下月|后天|打算|尚未|未入职|未离职|准备|考虑|想要|要离职|要入职|月底|等到|预计|可能|如果|是否|[？?；;\n]|[0-9]月",
        s,
    ):
        raise ValueError(
            "请只登记已经生效的一项变动。未来变动请在 Excel 中标为待入职或待离职。"
        )
    # 把单人增减的常见说法转换成入职、离职句式，再走原有核对流程。
    if not re.search(r"入职|离职|已离开|加入", s):
        matched = re.fullmatch(
            r"(?:请帮我|麻烦|请)?(增加|新增|减少|减员|移除|添加)(?:一名|一位)?(?:员工|同事|人员)?[：: ]*([^，,。]+)(.*)",
            s,
        )
        if matched:
            verb, person, detail = matched.groups()
            action = "离职" if verb in ("减少", "减员", "移除") else "入职"
            if re.search(r"和|以及|一起|还有|、|跟", person) and not any(
                r.name == person for r in t.rows
            ):
                raise ValueError("一次请只登记一人。")
            if (
                action == "离职"
                and detail
                and not re.fullmatch(r"[,，]\s*(?:编号)?[Nn]\d+", detail)
            ):
                raise ValueError("请只写一位离职者的姓名，可附上岗位编号。")
            s = person.strip() + action + detail
    verbs = re.findall("入职|离职|已离开|加入", s)
    if len(verbs) != 1:
        raise ValueError("一次请写一人，例如「张三入职了」或「张三离职了」。")
    action = "离职" if verbs[0] in ("离职", "已离开") else "入职"
    start, rest = s.split(verbs[0], 1)
    start = re.sub(r"(今天|已经|正式|现已|刚刚|已|，|,|\s)+$", "", start).strip()
    start = re.sub(
        r"^(请帮我登记|请登记|今天|员工|新员工|同事|请把|请将|请帮我把)", "", start
    )
    rest = re.sub(r"^[了，,：:\s]+", "", rest)
    ids = re.findall(r"\bN\d+\b", s, re.I) or re.findall(r"N\d+", s, re.I)
    ident = ids[0].upper() if ids else ""
    if ident and ident not in t.by:
        raise ValueError("未找到该编号。")
    name = start or re.split("[，,、 ]", rest)[0]
    name = re.sub(r"N\d+|[（）()，,：:]", "", name, flags=re.I).strip()
    if re.search(r"和|以及|还有|、|跟", start) and not any(
        r.name == name for r in t.rows
    ):
        raise ValueError("一次请只登记一人。")
    if action == "离职" or not start:
        matches = {
            r.name
            for r in t.rows
            if r.name
            and r.name not in VAC
            and (name.endswith(r.name) or name == r.name)
        }
        if len(matches) == 1:
            name = matches.pop()
    if action == "入职" and re.search(r"[,，、]", start):
        raise ValueError("请只在句首写一位入职者姓名。")
    if re.search(r"和|以及|同时|还有|及其|跟|一起|两人", name) and not any(
        r.name == name for r in t.rows
    ):
        raise ValueError("一次请只登记一人。")
    if (
        not re.fullmatch(r"[\u3400-\u9fff·]{2,12}|[A-Za-z .-]{2,30}", name)
        or name in VAC
        or "、" in s
    ):
        raise ValueError(
            "请把姓名放在句首，例如「张三入职人力资源部，担任专员，地点上海」。"
        )
    role = re.search(
        r"(?:岗位为?|担任|职务为?|任职|任|职位为?)[：:\s]*([^，,。\s]+)", rest
    )
    city = re.search(
        r"(?:工作地点|地点|工作地|驻地|工作城市|城市|工作在)[为在：:\s]*([^，,。\s]+)",
        rest,
    )
    place = (
        city[1]
        if city
        else next(
            (
                x
                for x in sorted(
                    {r.city for r in t.rows if r.city}, key=len, reverse=True
                )
                if x in re.split("[，, ]", rest)
            ),
            "",
        )
    )
    hints = [
        r
        for r in t.rows
        if r.label and r.label in s and r.label != name and r.kind != "岗位"
    ]
    # A short group name can follow much longer parent names. Prefer the
    # candidate whose organizational ancestors also occur in the request.
    # Equally good matches require the operator to choose in the form.
    mentioned = {r.id for r in hints}

    def rank(r):
        ancestor = r.parent
        matches = 0
        while ancestor:
            matches += ancestor in mentioned
            ancestor = t.by[ancestor].parent
        return (matches, len(r.label))

    best = max(map(rank, hints), default=None)
    exact = [r for r in hints if rank(r) == best]
    hint = exact[0].id if len(exact) == 1 else ""
    return action, name, ident, hint, role[1] if role else "", place


def change(t, action, name, target, role="", city="", text="", note=None):
    old = t.by[target]
    if action == "离职":
        if old.name != name or old.state not in ("在职", "待离职"):
            raise ValueError("请选定在职或待离职的对应任职记录。")
        new = replace(old, name="TBH", state="空缺", note="")
    else:
        if action == "新增":
            if not role:
                raise ValueError("新增岗位需要填写职务。")
            new = Node(
                name, role, city, "在职", role, target, nid(nextid(t.rows)), "岗位"
            )
            old = None
        else:
            if not (
                old.state == "空缺" or (old.state == "待入职" and old.name == name)
            ):
                raise ValueError("仅可填补空缺或确认同名待入职。")
            new = replace(
                old,
                name=name,
                state="在职",
                role=role or old.role,
                city=city or old.city,
                note="",
            )
    if note is not None:
        new = replace(new, note=note)
    if action == "新增" and not manager(new.note):
        leader = t.by[target]
        if leader.name and leader.state in ("在职", "待离职"):
            new = replace(new, note=manager_note(new.note, leader.name, False))
    if old and old.kind == "岗位":
        label = old.label
        if old.name in label:
            label = label.replace(old.name, "").strip("- ") or new.role or "岗位"
        if action != "离职":
            label = re.sub(r"[- ]?空缺", "", label) or new.role or "岗位"
        new = replace(new, label=label)
    rows = [new if r == old else r for r in t.rows]
    if action == "离职":
        rows = clear_departures(rows, {target: name})
    if not old:
        rows.append(new)
    stamp = datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S")
    event = [stamp, action, new.id, new.label]
    for key in ["name", "state", "role", "city"]:
        event.extend([getattr(old, key, ""), getattr(new, key)])
    return Tree(rows, t.log + [event + [text]]), new
