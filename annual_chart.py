"""Annual charts are views. No inferred leader or reporting line is saved to the roster."""

from dataclasses import replace
from collections import Counter
from annual import ACTIVE, counts, expanded, year
from chart import chart, units
from panorama import panorama, departments
from roster import Tree, manager


def branch(t, key):
    yield t.by[key]
    for child in t.kids[key]:
        yield from branch(t, child.id)


def staffing(stats):
    return f"{stats['实占']}人 · {stats['HC']} HC"


def include_staffing(t, view, page):
    """Count the original rows, including people merged into their unit's box."""
    for box in page["boxes"]:
        node = view.by[box["id"]]
        if node.kind == "岗位":
            if expanded(t):
                post = t.by[node.id]
                line1 = " ".join(filter(None, [post.name, post.territory]))
                line2 = "  ".join(filter(None, [post.role or post.label, post.city]))
                parts = [line1, line2]
                if post.state in (
                    "人选待定",
                    "兼任",
                    "兼任待核",
                    "多岗待核",
                    "待入职",
                    "待离职",
                ):
                    parts.append(post.state)
                w, h = box["w"], box["h"]
                box["tx"] = [
                    (
                        s,
                        round(
                            min(
                                11.5 if i == 0 else 10.2,
                                h * 0.76 / len(parts),
                                0.927 * w / max(1, units(s)),
                            ),
                            2,
                        ),
                        i == 0,
                    )
                    for i, s in enumerate(parts)
                ]
            continue
        stats = counts(branch(t, node.id))
        parts = [node.label]
        if node.state == "空缺":
            parts.append(" ".join(filter(None, ["TBH", node.territory])))
            box["style"] = "vac"
        elif node.name:
            role = (
                node.state
                if node.state in ("兼任", "兼任待核", "多岗待核")
                else node.role
            )
            who = " ".join(filter(None, [node.name, node.territory]))
            parts.append(
                "  ".join(filter(None, (who, role, node.city if expanded(t) else "")))
            )
        parts.append(staffing(stats))
        w, h = box["w"], box["h"]
        ceiling = h * 0.775 / len(parts)
        box["tx"] = [
            (
                s,
                round(
                    min(11.5 if i == 0 else 10.4, ceiling, w * 0.93 / max(1, units(s))),
                    2,
                ),
                i == 0,
            )
            for i, s in enumerate(parts)
        ]


def display_tree(t):
    """Combine a department with one locally supported lead in the drawing only."""
    leads = {}
    nested = {}
    for unit in t.rows:
        if unit.kind == "岗位":
            continue
        posts = [p for p in t.kids[unit.id] if p.kind == "岗位"]
        if not posts:
            continue
        jobs = [p for p in posts if p.state in ACTIVE]
        reports = Counter(
            manager(r.note) for r in branch(t, unit.id) if r.kind == "岗位"
        )
        # Keep assistants next to their named manager even inside a shared office.
        for p in jobs:
            if p.role.endswith(("总经理助理", "秘书")) and manager(p.note):
                bosses = [
                    a
                    for a in jobs
                    if a.name == manager(p.note)
                    and a != p
                    and not a.role.endswith(("秘书", "助理"))
                ]
                if len(bosses) == 1:
                    nested[p.id] = bosses[0].id
        heads = [
            p
            for p in jobs
            if p.role.endswith(("执行长", "总监", "区域负责人", "大区负责人"))
            or (expanded(t) and p.role in ("营运长", "总经理"))
        ]
        if expanded(t) and unit.label in ("CEO室", "总经理室"):
            title = {"CEO室": "执行长", "总经理室": "总经理"}[unit.label]
            heads = [p for p in jobs if p.role == title]
        if not heads:
            heads = [
                p
                for p in jobs
                if reports[p.name]
                and p.role.endswith(("主管", "经理", "主任", "总监", "负责人", "店长"))
            ]
        if (
            not heads
            and len(jobs) == 1
            and jobs[0].state in ("兼任待核", "兼任")
            and any(c.kind != "岗位" for c in t.kids[unit.id])
        ):
            heads = jobs
        # Keep the vacancy in the underlying roster for HC and future hiring.
        # Only an unambiguous regional lead can occupy the region header.
        if not heads:
            heads = [
                p
                for p in posts
                if p.state == "空缺" and p.role.endswith(("大区负责人", "区域负责人"))
            ]
        if len(heads) == 1:
            leads[unit.id] = heads[0]
    omitted = {r.id for r in leads.values()}
    rows = []
    for n in t.rows:
        if n.id in omitted:
            continue
        if n.id in leads:
            head = leads[n.id]
            n = replace(
                n,
                name=head.name,
                role=head.role,
                city=head.city,
                state=head.state,
                territory=head.territory,
            )
        if n.id in nested and nested[n.id] not in omitted:
            n = replace(n, parent=nested[n.id])
        if n.state == "空缺" and not n.role:
            n = replace(n, role="招聘中")
        if n.state == "人选待定":
            n = replace(n, role="人选待定" + ("  " + n.role if n.role else ""))
        elif n.state in ("兼任", "兼任待核", "多岗待核"):
            n = replace(
                n,
                role=n.state
                if n.state != "多岗待核"
                else "区域负责人 · 多岗待核"
                if n.role == "区域负责人"
                else n.state,
            )
        rows.append(n)
    view = Tree(rows)
    view.leads = {k: v.id for k, v in leads.items()}
    return view


def page_for(t, key, view=None):
    if not year(t):
        return panorama(t, key)
    view = view or display_tree(t)
    if key not in view.by:
        key = t.by[key].parent
    page = panorama(view, key)
    stats = counts(list(branch(t, key)))
    for box in page["boxes"]:
        node = view.by[box["id"]]
        if node.state in ("人选待定", "兼任", "兼任待核", "多岗待核"):
            box["style"] = "pending"
    include_staffing(t, view, page)
    info = [f"在岗 {stats['实占']} 人", f"编制 {stats['HC']} HC"]
    for field, lab in [
        ("空缺", "招聘"),
        ("人选待定", "人选待定"),
        ("兼任合计", "兼任不重复计编"),
        ("多岗待核", "多岗暂分别计编"),
        ("待入职", "待入职"),
        ("待离职", "待离职"),
    ]:
        if stats[field]:
            info.append(f"{lab} {stats[field]}")
    page.update(
        tip="　".join(info),
        title=year(t) + "年 " + page["title"] if year(t).isdigit() else page["title"],
        staff=stats["实占"],
        hc=stats["HC"],
    )
    return page


def office_overview(t, units_list):
    """Keep the executive reporting chain and the workbook's first-occurrence order."""
    from math import ceil

    view = display_tree(t)
    ceo = next(n for n in view.kids[t.root.id] if n.label == "CEO室")
    gm = next(n for n in view.kids[ceo.id] if n.label == "总经理室")
    peers = [n for n in view.kids[ceo.id] if n != gm]
    aides = [n for n in view.kids[gm.id] if n.kind == "岗位"]
    groups = [n for n in view.kids[gm.id] if n.kind != "岗位"]
    # Unusual mixed hierarchies use the same layout engine as department pages.
    if (
        len(peers) > 6
        or len(aides) > 2
        or len(view.kids[t.root.id]) != 1
        or not groups
        or any(view.kids[n.id] for n in peers + aides if n.kind == "岗位")
    ):
        reduced = Tree(
            [
                n
                for n in view.rows
                if n.id in {t.root.id, ceo.id, gm.id}
                or n.id in {e.id for e in units_list}
                or n.parent in (ceo.id, gm.id, t.root.id)
            ]
        )
        page = panorama(reduced, t.root.id)
        boxes = page["boxes"]
        lines = page["lines"]
    else:
        boxes, lines = [], []

        def put(n, x, y, style, w=130, h=48):
            boxes.append(dict(id=n.id, x=x - w / 2, y=y, w=w, h=h, style=style))

        put(t.root, 480, 14, "root", 144, 42)
        put(ceo, 480, 72, "major")
        put(gm, 480, 152, "major")
        lines.extend([(480, 56, 480, 72), (480, 120, 480, 152)])
        left = ceil(len(peers) / 2)
        step = min(166, 450 / (left + 0.45))
        for i, n in enumerate(peers):
            x = 480 + (i - left + (i >= left)) * step
            put(n, x, 152, "job" if n.kind == "岗位" else "major", min(130, step * 0.9))
            lines.extend([(480, 136, x, 136), (x, 136, x, 152)])
        for i, n in enumerate(aides):
            sign = 1 if i == 0 else -1
            put(
                n,
                480 + sign * 172,
                212,
                "assistant" if n.role.endswith(("助理", "秘书")) else "job",
                130,
                40,
            )
            lines.append((480, 232, 480 + sign * 107, 232))
        rail = 267 if aides else 231
        lines.append((480, 200, 480, rail))
        pairs = min(3, ceil(len(groups) / 2))
        steps = ceil(len(groups) / (pairs * 2))
        dy = min(100, (480 - rail - 9) / steps)
        h = min(64, dy * 0.82)
        anchors = [480 + (i - (pairs - 1) / 2) * 310 for i in range(pairs)]
        lines.append((anchors[0], rail, anchors[-1], rail))
        ends = {}
        for j, n in enumerate(groups):
            x = anchors[j // 2 % pairs]
            sign = 1 if j % 2 else -1
            mid = rail + 8 + (j // (pairs * 2) + 0.5) * dy
            put(n, x + sign * 76, mid - h / 2, "major", 132, h)
            lines.append((x, mid, x + sign * 10, mid))
            ends[x] = mid
        lines.extend((x, rail, x, mid) for x, mid in ends.items())
    total = counts(t.rows)
    page = dict(
        root=t.root.id,
        boxes=boxes,
        lines=lines,
        staff=total["实占"],
        hc=total["HC"],
        title=(year(t) + "年 " if year(t).isdigit() else "") + "集团组织架构",
        tip=f"在岗 {total['实占']} 人　编制 {total['HC']} HC　招聘 {total['空缺']} 岗　人选待定 {total['人选待定']} 岗　兼任 {total['兼任合计']} 条不重复计编",
    )
    include_staffing(t, view, page)
    for box in boxes:
        post = t.by[box["id"]]
        # Show the CEO office's COO as a regular executive only on the overview.
        # Keep the assignment status for counting, exports and all detail views.
        if (
            post.parent == ceo.id
            and post.kind == "岗位"
            and post.role == "营运长"
            and post.state == "兼任"
        ):
            box["style"] = "job"
            box["tx"] = box["tx"][:2]
            continue
        if box["id"] == t.root.id:
            box["tx"] = [(t.root.label, 15, True), (staffing(total), 12, False)]
        elif box["id"] == ceo.id and box["h"] >= 48:
            direct = counts(t.kids[ceo.id])
            box["tx"] = [
                (s, min(size, 10 if i == 0 else 9), bold)
                for i, (s, size, bold) in enumerate(box["tx"][:-1])
            ]
            box["tx"].extend(
                [
                    (f"直属 {direct['在职任职']} 人 · {direct['HC']} HC", 9, False),
                    ("含下属 " + staffing(counts(branch(t, ceo.id))), 9, False),
                ]
            )
        elif (
            view.by[box["id"]].state in ("兼任", "兼任待核", "多岗待核", "人选待定")
            and view.by[box["id"]].kind == "岗位"
        ):
            box["style"] = "pending"
        elif box["h"] >= 60:
            box["tx"] = [
                (
                    s,
                    round(
                        min(
                            13 if i == 0 else 11.6, box["w"] * 0.936 / max(1, units(s))
                        ),
                        2,
                    ),
                    bold,
                )
                for i, (s, _, bold) in enumerate(box["tx"])
            ]
    return page


def overview(t):
    """Two columns hang from each independent vertical stem. No implied peer reporting."""
    from math import ceil

    root = t.root
    units_list = departments(t)
    if expanded(t) and " CEO层级" in t.root.note:
        return office_overview(t, units_list)
    total = counts(t.rows)
    boxes = []
    lines = []

    def box(uid, center, y, w, h, style, parts):
        tx = [
            (s, round(min(fs, w * 0.945 / max(1, units(s))), 2), j == 0)
            for j, (s, fs) in enumerate(parts)
        ]
        boxes.append(dict(id=uid, x=center - w / 2, y=y, w=w, h=h, style=style, tx=tx))

    box(
        root.id,
        480,
        55,
        164,
        56,
        "root",
        [(root.label, 16), (staffing(total), 13)],
    )
    pairs = min(3, ceil(len(units_list) / 2))
    rows = ceil(len(units_list) / (2 * pairs))
    dx = min(312, 934 / pairs)
    dy = min(142, 312 / rows)
    h = min(83, dy * 0.82)
    w = min(134, dx * 0.442)
    ys = 155 + (312 - rows * dy) / 2 + (dy - h) / 2
    rail = 134
    lines.append((480, 111, 480, rail))
    anchors = [480 + (i - (pairs - 1) / 2) * dx for i in range(pairs)]
    if len(anchors) > 1:
        lines.append((anchors[0], rail, anchors[-1], rail))
    for i, x in enumerate(anchors):
        n = 0
        for j in range(rows):
            for side in range(2):
                k = j * 2 * pairs + 2 * i + side
                if k >= len(units_list):
                    break
                unit = units_list[k]
                stats = counts(list(branch(t, unit.id)))
                mid = x + (w / 2 + 10) * (1 if side else -1)
                y = ys + j * dy
                extra = "　".join(
                    f"{label} {stats[field]}"
                    for field, label in [
                        ("空缺", "招聘"),
                        ("人选待定", "待定"),
                        ("兼任合计", "兼任"),
                    ]
                    if stats[field]
                )
                parts = [
                    (unit.label, min(13, h * 0.22)),
                    (staffing(stats), min(13, h * 0.23)),
                ]
                if extra:
                    parts.append((extra, min(10, h * 0.185)))
                box(unit.id, mid, y, w, h, "major", parts)
                lines.append((x, y + h / 2, x + (10 if side else -10), y + h / 2))
                n = j + 1
        lines.append((x, rail, x, ys + (n - 1) * dy + h / 2))
    fields = [
        f"{len(units_list)} 个一级部门",
        f"{total['记录']} 条记录",
        f"招聘 {total['空缺']} 岗",
        f"人选待定 {total['人选待定']} 岗",
    ]
    if total["兼任合计"]:
        fields.append(f"{total['兼任合计']} 条兼任不重复计编")
    if total["多岗待核"]:
        fields.append(f"{total['多岗待核']} 条多岗暂分别计编")
    title = (year(t) + "年 " if year(t).isdigit() else "") + "集团组织架构"
    return dict(
        root=root.id,
        title=title,
        tip="　".join(fields),
        boxes=boxes,
        lines=lines,
        staff=total["实占"],
        hc=total["HC"],
    )


def annual_pages(t):
    view = display_tree(t)
    return [overview(t)] + [page_for(t, n.id, view) for n in departments(t)]


def details(t):
    if not year(t):
        return chart(t)
    view = display_tree(t)
    pages = chart(view)
    for p in pages:
        include_staffing(t, view, p)
        for b in p["boxes"]:
            if view.by[b["id"]].state in ("兼任待核", "多岗待核", "人选待定", "兼任"):
                b["style"] = "pending"
        p["tip"] = (
            "组织框显示在岗人数和编制。兼任只在主岗计入人数和编制，招聘及待定岗只计编制。"
        )
    return pages
