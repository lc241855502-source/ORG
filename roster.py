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
        raise ValueError("找不到「组织名册」或原路径版的「组织架构表」。")
    book.close()
    return Tree(rows, logs)


def workbook(t):
    # 使用配套模板。只把确认过的值写入单元格，用户输入永远按文本写入。
    from copy import deepcopy

    buf = BytesIO()
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with ZipFile(TEMPLATE) as seed, ZipFile(buf, "w", ZIP_DEFLATED) as out:
        for path in seed.namelist():
            body = seed.read(path)
            if path in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"):
                main = path.endswith("1.xml")
                doc = E.fromstring(body)
                grid = doc.find(ns + "sheetData")
                models = list(grid)
                for row in models[1:]:
                    grid.remove(row)
                lines = [astuple(n) for n in t.rows] if main else t.log
                for i, vals in enumerate(lines, 2):
                    row = deepcopy(models[3 if main else 1])
                    row.set("r", str(i))
                    for j, (c, v) in enumerate(zip(row, vals)):
                        if main:
                            sample = (
                                (
                                    4
                                    if vals[3] == "空缺"
                                    else 5
                                    if vals[3].startswith("待")
                                    else 3
                                )
                                if j == 3
                                else (3 if vals[7] == "岗位" else 1)
                            )
                            c.set("s", models[sample][j].get("s", "0"))
                        c.set("r", chr(65 + j) + str(i))
                        for elm in list(c):
                            c.remove(elm)
                        c.attrib.pop("t", None)
                        if clean(v):
                            if isinstance(v, (int, float)):
                                E.SubElement(c, ns + "v").text = str(v)
                            else:
                                c.set("t", "inlineStr")
                                E.SubElement(
                                    E.SubElement(c, ns + "is"), ns + "t"
                                ).text = clean(v)
                    grid.append(row)
                fil = E.Element(
                    ns + "autoFilter",
                    ref=f"A1:{'J' if main else 'M'}{max(2, len(lines) + 1)}",
                )
                existing = doc.find(ns + "autoFilter")
                if existing is not None:
                    doc.remove(existing)
                grid.addnext(fil)
                body = E.tostring(doc, encoding="UTF-8", xml_declaration=True)
            out.writestr(path, body)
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
    longest = max((len(r.label) for r in hints), default=0)
    exact = [r for r in hints if len(r.label) == longest]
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
    if old and old.kind == "岗位":
        label = old.label
        if old.name in label:
            label = label.replace(old.name, "").strip("- ") or new.role or "岗位"
        if action != "离职":
            label = re.sub(r"[- ]?空缺", "", label) or new.role or "岗位"
        new = replace(new, label=label)
    rows = [new if r == old else r for r in t.rows]
    if not old:
        rows.append(new)
    stamp = datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S")
    event = [stamp, action, new.id, new.label]
    for key in ["name", "state", "role", "city"]:
        event.extend([getattr(old, key, ""), getattr(new, key)])
    return Tree(rows, t.log + [event + [text]]), new
