"""单笔人事变动识别和名册更新。"""

import re
from dataclasses import replace
from datetime import datetime, timedelta, timezone

CANCEL = "岗位取消"
_CANCEL_VERB = r"取消|撤销|裁撤|撤掉"
_POSITION = r"空缺岗位|空岗位|空岗|岗位|职位|编制|HC"


def nextid(items, logs=()):
    """Cancelled positions must never be mistaken for later new hires."""
    keys = [r.id for r in items]
    keys.extend(str(event[2]) for event in logs if len(event) > 2)
    return 1 + max((int(k[1:]) for k in keys if re.fullmatch(r"N\d+", k)), default=0)


def cancellation_targets(t, text):
    """Resolve one cancellation, preserving all exact matches for manual selection."""
    s = re.sub(r"\s+", "", text.strip().strip("。！!"))
    s = re.sub(r"^(?:请帮我|麻烦|请)?(?:登记)?(?:把|将)?", "", s)
    # Explicitly cancelling the same leaver's role is a single change.
    s = re.sub(
        r"^([^，,、]+?)(?:已)?离职了?[，,]((?:岗位|编制|HC)(?:已)?取消了?)$",
        r"\1\2",
        s,
        flags=re.I,
    )
    if (
        len(re.findall(_CANCEL_VERB, s)) != 1
        or re.search(
            r"入职|离职|加入|离开|新增|增加|减少|保留|暂|未|不|没|待|计划|将|拟|明天|下周|下月|后天|准备|考虑|想要|可能|如果|是否|预计|月底|[0-9]月|[？?；;、]|以及|同时|两个|全部",
            s,
        )
        or "\n" in text.strip()
    ):
        raise ValueError("一次只登记一个已生效的岗位取消。")
    ids = re.findall(r"N\d+", s, re.I)
    if len(ids) > 1:
        raise ValueError("一次只能取消一个岗位，请只提供一个编号。")
    ident = ids[0].upper() if ids else ""
    if ident and ident not in t.by:
        raise ValueError("未找到该编号，请在「查询名册」核对。")
    if not ident and not re.search(_POSITION, s, re.I):
        raise ValueError("请明确写出岗位，例如「张三岗位取消」或「取消岗位 N0004」。")
    vacancy = bool(re.search("空缺|空岗|TBH", s, re.I))
    query = re.sub(r"(?:已经|现已|已)?(?:" + _CANCEL_VERB + r")了?", "", s)
    query = re.sub(r"(?:编号[：:]?)?N\d+", "", query, flags=re.I)
    query = re.sub(
        r"TBH-P|TBH|" + _POSITION + r"|空缺|[：:，,（）()]", "", query, flags=re.I
    )
    query = query.strip("的").removeprefix("姓名")
    matches = []
    for r in t.rows:
        if (
            r.state == "组织"
            or (ident and r.id != ident)
            or (vacancy and r.state != "空缺")
        ):
            continue
        if query:
            # Match whole names or titles, optionally qualified by a department.
            values = {re.sub(r"\s+", "", v) for v in (r.name, r.role, r.label) if v}
            ancestors = t.paths[r.id].split(" > ")
            if r.kind == "岗位":
                ancestors = ancestors[:-1]
            prefixes = {re.sub(r"\s+", "", a) for a in ancestors}
            if query not in values and not any(
                query.startswith(prefix)
                and query[len(prefix) :].removeprefix("的") in values
                for prefix in prefixes
            ):
                continue
        matches.append(r)
    if not matches:
        raise ValueError("未找到匹配的岗位，请核对姓名或岗位编号。仅组织节点不能取消。")
    return matches


def destinations(t, old):
    """Exclude the outgoing post and its entire subtree, including nested teams."""
    excluded = set()
    pending = [old.id]
    while pending:
        key = pending.pop()
        excluded.add(key)
        pending.extend(r.id for r in t.kids[key])
    return [
        r.id
        for r in t.rows
        if r.id not in excluded and (r.kind != "岗位" or t.kids[r.id])
    ]


def check_cancellation(t, old, reassign_to=""):
    if old.state == "组织":
        raise ValueError("仅组织节点不能取消，请选择具体的任职或空缺岗位。")
    if old.kind == "岗位" and not old.parent:
        raise ValueError("不能取消根岗位，请先调整组织归属。")
    if old.kind == "岗位" and t.kids[old.id]:
        if reassign_to not in destinations(t, old):
            raise ValueError("该岗位仍有下属，请先为下属选择有效的新上级。")
    elif reassign_to:
        raise ValueError("此项岗位取消无需调整下属。")


def _cancel(t, old, name, text, reassign_to):
    from roster import Tree, clear_departures, manager, manager_note

    check_cancellation(t, old, reassign_to)
    if name != old.name:
        raise ValueError("姓名与岗位编号不一致，请重新识别。")
    if text and old not in cancellation_targets(t, text):
        raise ValueError("所选岗位与原句不一致，请重新识别。")
    rows = []
    if reassign_to:
        parent = t.by[reassign_to]
        boss = parent.name if parent.state == "在职" else ""
        text += f"。直属下级转至 {reassign_to}"
    for r in t.rows:
        if reassign_to and r.parent == old.id:
            note = r.note
            if r.state != "组织" and manager(note) in ("", old.name):
                note = manager_note(note, boss, False)
            r = replace(r, parent=reassign_to, note=note)
        if r.id != old.id:
            rows.append(r)
        elif r.kind != "岗位":
            # A person can occupy the same node that anchors a whole department.
            rows.append(replace(r, name="", role="", city="", state="组织", note=""))
    rows = clear_departures(rows, {old.id: old.name})
    event = [
        _stamp(),
        CANCEL,
        old.id,
        old.label,
        old.name,
        "",
        old.state,
        "已取消",
        old.role,
        "",
        old.city,
        "",
        text,
    ]
    return Tree(rows, t.log + [event]), old


def _stamp():
    return datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S")


def parse(text, t):
    """一次识别一项已生效的入职、离职或岗位取消。"""
    from roster import VAC

    if re.search(_CANCEL_VERB, text):
        matches = cancellation_targets(t, text)
        names = {r.name for r in matches}
        name = next(iter(names)) if len(names) == 1 else ""
        return CANCEL, name, matches[0].id if len(matches) == 1 else "", "", "", ""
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
        raise ValueError(
            "请登记一项变动，例如「张三入职了」「张三离职了」或「张三岗位取消」。"
        )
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


def change(
    t,
    action,
    name,
    target,
    role="",
    city="",
    text="",
    note=None,
    *,
    reassign_to="",
    territory=None,
):
    from roster import Node, Tree, clear_departures, manager, manager_note, nid

    if target not in t.by:
        raise ValueError("目标岗位已不存在，请重新识别。")
    old = t.by[target]
    if action == CANCEL:
        return _cancel(t, old, name, text, reassign_to)
    if action not in ("新增", "入职", "离职"):
        raise ValueError("无法识别的变动类型。")
    if action == "离职":
        if old.name != name or old.state not in (
            "在职",
            "待离职",
            "兼任",
            "兼任待核",
            "多岗待核",
        ):
            raise ValueError("请选定在职或待离职的对应任职记录。")
        new = replace(old, name="TBH", state="空缺", note="")
    else:
        if action == "新增":
            if not role:
                raise ValueError("新增岗位需要填写职务。")
            new = Node(
                name,
                role,
                city,
                "在职",
                role,
                target,
                nid(nextid(t.rows, t.log)),
                "岗位",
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
    if territory is not None and action != "离职":
        new = replace(new, territory=territory)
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
    stamp = _stamp()
    event = [stamp, action, new.id, new.label]
    for key in ["name", "state", "role", "city"]:
        event.extend([getattr(old, key, ""), getattr(new, key)])
    return Tree(rows, t.log + [event + [text]]), new
