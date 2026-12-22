"""从一棵组织树生成分页图和可编辑的 PowerPoint。"""

import math
import unicodedata


def batches(items, size):
    for i in range(0, len(items), size):
        yield items[i : i + size]


def units(s):
    return sum(
        1
        if unicodedata.east_asian_width(ch) in "WFA"
        else (0.33 if ch == " " else 0.61)
        for ch in s
    )


def join(*parts):
    return "  ".join(v for v in parts if v)


def duties(n):
    return n.note.partition("职责：")[2].split("。")[0].strip()


def aide(n):
    return n.kind == "岗位" and n.role.endswith("总经理助理")


def overview(t, n):
    children = t.kids[n.id]
    staff = [a for a in children if aide(a) and not t.kids[a.id]]
    major = [a for a in children if a not in staff]
    return (
        n.label == "总经理室"
        and len(staff) <= 1
        and bool(major)
        and sum(max(1, math.ceil(len(t.kids[a.id]) / 7)) for a in major) <= 10
        and all(len(t.kids[a.id]) <= 14 for a in major)
    )


def span(children):
    return max(1, math.ceil(len(children) / 8))


def plan(t):
    """Plan department groups without creating new people for scope labels."""
    pages = []

    def visit(n):
        kids = t.kids[n.id]
        if not kids:
            if n == t.root:
                pages.append((n, [], True))
            return
        if overview(t, n):
            pages.append((n, [(a, t.kids[a.id]) for a in kids], True))
            for a in kids:
                if t.kids[a.id]:
                    visit(a)
            return
        if n == t.root or not any(t.kids[a.id] for a in kids):
            for chunk in batches(kids, 24):
                pages.append((n, [(a, []) for a in chunk], True))
            for a in kids:
                if t.kids[a.id]:
                    visit(a)
            return

        # Large branches get their own details. Other children share a grid.
        groups = []
        later = []
        for a in kids:
            members = t.kids[a.id]
            if len(members) > 16 or (
                len(members) > 8 and any(t.kids[m.id] for m in members)
            ):
                later.append(a)
                members = []
            else:
                deeper = [m for m in members if t.kids[m.id]]
                if len(deeper) >= 2 and len(members) <= 8:
                    later.append(a)
                else:
                    later.extend(deeper)
            groups.append((a, members))

        def pack(items):
            # Minimize slides, then keep column counts balanced between them.
            best = [(0, 0, [])]
            for end in range(1, len(items) + 1):
                width = 0
                options = []
                for start in range(end - 1, max(-1, end - 7), -1):
                    width += span(items[start][1])
                    if width > 6:
                        break
                    cnt, cost, previous = best[start]
                    options.append(
                        (cnt + 1, cost + width**2, previous + [items[start:end]])
                    )
                best.append(min(options, key=lambda x: x[:2]))
            return best[-1][2]

        regions = [g for g in groups if g[0].label.endswith("区")]
        other = [g for g in groups if g not in regions]
        if (
            6 < len(groups) <= 10
            and sum(bool(m) for a, m in groups) <= 3
            and all(len(m) <= 1 for a, m in groups)
        ):
            # Keep small teams on a single slide with managers directly over their reports.
            pages.append((n, groups, False))
            for a in later:
                visit(a)
            return
        if len(regions) > 6 and other and not any(len(m) > 8 for _, m in regions):
            blocks = pack(regions) + pack(other)
        else:
            blocks = pack(groups)
        for block in blocks:
            pages.append((n, block, False))
        for a in later:
            visit(a)

    visit(t.root)
    return pages


def chart(t):
    pages = plan(t)
    result = [
        _layout_page(t, pages, index, *entry) for index, entry in enumerate(pages, 2)
    ]
    assert {b["id"] for p in result for b in p["boxes"]} == set(t.by)
    return result


# Logical pixels on a 960 x 540 slide. All ranks share the same fixed cap.
BOX_SIZE = (132, 42)


def _layout_page(t, pages, i, root, groups, summary):
    assistants = []
    office = overview(t, root)
    body = [(a, ch) for a, ch in groups if not (aide(a) and not ch)] if office else []
    widths = [max(1, math.ceil(len(ch) / 7)) for a, ch in body]
    # Widths are branch footprints, never multipliers of the node dimensions.
    tracks = sum(widths)
    dx = min(154, 918 / max(1, tracks))
    dense = tracks > 6
    w, h = (min(BOX_SIZE[0], math.floor(dx) - 12), 36) if dense else BOX_SIZE
    boxes = []
    labels = []
    lines = []

    def line(x, y, xx, yy):
        if abs(x - xx) + abs(y - yy) > 0.01:
            lines.append((x, y, xx, yy))

    def fork(cx, y, xs, y2, mid=None):
        if not xs:
            return
        if mid is None:
            mid = (y + y2) / 2
        line(cx, y, cx, mid)
        line(min([cx] + xs), mid, max([cx] + xs), mid)
        for x in xs:
            line(x, mid, x, y2)

    def box(r, cx, y, *, top=False, compact=False, parts=None, style=None):
        flag = r.state if r.state in ("待离职", "待入职") else ""
        org = r.kind != "岗位"
        hc = "14+2" if str(r.hc) == "14+2残疾人" else r.hc
        label = r.label + (f"（{hc}）" if str(hc) else "")
        if not style:
            style = (
                "root"
                if top
                else (
                    "vac"
                    if r.state == "空缺"
                    else "pending"
                    if flag
                    else "unit"
                    if org
                    else "job"
                )
            )
        if parts is None:
            if org:
                parts = [label, join(r.name, r.role), join(r.city, flag)]
                if compact and dense:
                    who = r.name or r.role.split("  ")[0]
                    if "（代）" in r.role:
                        who += "（代）"
                    parts = [label, join(who, flag)]
                elif dense:
                    parts = [label, r.name, join(r.role, flag)]
                if top and dense:
                    parts = [label, join(r.name, r.role), join(r.city, flag)]
            else:
                tag = (
                    r.label
                    if (
                        not r.role
                        or (
                            "-" not in r.label
                            and r.label not in r.role
                            and r.label != r.name
                        )
                    )
                    else ""
                )
                if "兼东北区" in r.note:
                    tag = join(tag, "兼东北区负责人")
                parts = [
                    join(r.name, r.role),
                    join(tag, r.city if r.city not in tag else "", flag),
                ]
                if duties(r):
                    parts = [join(r.name, r.role, r.city, flag), duties(r)]
                if dense and compact and units(parts[0]) > 8 and not duties(r):
                    parts = [r.name, join(r.role, flag)]
            if (
                not top
                and not compact
                and len(parts) == 2
                and units(parts[0]) > 10.5
                and not duties(r)
            ):
                parts = [r.name, r.role, parts[1]]
        parts = [s for s in parts if s] or [label]
        # Standard typography; wrap onto the available lines before fitting long names.
        sizes = (10.5, 9.4, 9.0) if dense else (11.8, 10.8, 10)
        if (
            len(parts) == 2
            and units(parts[0]) > 10
            and r.name
            and not org
            and not duties(r)
        ):
            parts = [r.name, r.role, parts[1]]
        tx = []
        for j, s in enumerate(parts):
            size = min(sizes[min(j, 2)], (w - 6) / max(1, units(s) * 1.02))
            tx.append((s, round(size, 2), j == 0))
        boxes.append(
            {
                "id": r.id,
                "style": style,
                "x": cx - w / 2,
                "y": y,
                "w": w,
                "h": h,
                "tx": tx,
            }
        )

    def stem(cx, start, items, y, step, lanes, dx, draw, anchor=None):
        width, height = w, h
        anchor = cx if anchor is None else anchor
        # A shared vertical spine sits in the gutter, outside all boxes.
        if not items:
            return
        if len(items) == 1:
            fork(anchor, start, [cx], y)
            draw(items[0], cx, y)
            return
        xs = []
        for c in range(lanes):
            twin = lanes == 2
            x = cx + (c - (lanes - 1) / 2) * dx
            base = cx if twin else x - dx / 2
            if base not in xs:
                xs.append(base)
            col = items[c::lanes]
            if c == 0:
                line(base, y, base, y + (len(col) - 1) * step + height / 2)
            for row, a in enumerate(col):
                yy = y + row * step
                line(
                    base,
                    yy + height / 2,
                    x + (width / 2 if x < base else -width / 2),
                    yy + height / 2,
                )
                draw(a, x, yy)
        fork(anchor, start, xs, y)

    title = "集团组织架构" if root == t.root else root.label
    multi = sum(a == root for a, _, _ in pages) > 1
    if not summary and multi:
        names = [a.label for a, _ in groups if a.kind != "岗位"]
        if names:
            title += " · " + (
                names[0] + "至" + names[-1] if len(names) > 1 else names[0]
            )
    if duties(root):
        title = join(root.name, "业务职责与团队")
    if groups and all(a.kind == "岗位" for a, _ in groups) and multi:
        title = root.label + " · " + (groups[0][0].name or groups[0][0].label) + "等"
    if (
        len(groups)
        and not summary
        and len(groups) < 5
        and all(a.kind != "岗位" for a, _ in groups)
        and multi
        and units(join(*(a.label for a, _ in groups))) < 16
    ):
        title = root.label + " · " + "、".join(a.label for a, _ in groups)

    def scope(x, y, s):
        labels.append(
            {
                "x": x - w / 2,
                "y": y,
                "w": w,
                "h": h,
                "style": "scope",
                "tx": [(s, min(10.5 if dense else 11.8, (w - 6) / units(s)), True)],
            }
        )

    if office:
        title = root.label + " · 部门与区域"
        assistants = [a for a, ch in groups if aide(a) and not ch]
        start = 480 - tracks * dx / 2
        branches = [
            start + dx * (sum(widths[:j]) + k / 2) for j, k in enumerate(widths)
        ]
        # Space the first level evenly. Only the connectors follow the wider child grids.
        step = min(164, (branches[-1] - branches[0]) / max(1, len(body) - 1))
        centers = [480 + (k - (len(body) - 1) / 2) * step for k in range(len(body))]
        # Avoid crossing when many double columns are clustered at just one side.
        stems = [
            bx if lanes > 1 or len(ch) == 1 and not duties(a) else bx - dx / 2
            for bx, lanes, (a, ch) in zip(branches, widths, body)
        ]
        if step < w + 6 or any(
            max(centers[k], stems[k]) + 4 >= min(centers[k + 1], stems[k + 1])
            for k in range(len(body) - 1)
        ):
            centers = branches
        box(root, 480, 26, top=True)
        if assistants:
            a = assistants[0]
            line(480, 91, 630 - w / 2, 91)
            box(
                a,
                630,
                91 - h / 2,
                parts=[
                    join(a.name, a.role),
                    join(a.city, a.state if a.state != "在职" else ""),
                ],
                style="assistant" if a.state == "在职" else None,
            )
        first = 127 if dense else 129
        fork(480, 26 + h, centers, first, 119)
        for (a, ch), cx, bx, lanes in zip(body, centers, branches, widths):
            custom = None
            if duties(a):
                custom = [a.name, a.role]
            elif dense and units(a.label) > 8 and not a.name and not a.role:
                custom = a.label.replace("暨", "暨|").split("|")
            box(
                a,
                cx,
                first,
                parts=custom,
                style="major" if a.state in ("在职", "组织") else None,
            )

            def small(n, x, y):
                if isinstance(n, str):
                    scope(x, y, n)
                else:
                    box(n, x, y, compact=True)

            extra = [
                s
                for s in duties(a).split("、")
                if s and not any(c.label.startswith(s) for c in ch)
            ]
            if len(ch) + len(extra) > 7 * lanes:
                extra = []
            step_y = (481 - 185 - h) / 6
            stem(bx, first + h, extra + ch, 185, step_y, lanes, dx, small, anchor=cx)
    elif duties(root) and len(groups) == 1 and 0 < len(groups[0][1]) <= 6:
        a, team = groups[0]
        work = [s for s in duties(root).split("、") if s and not a.label.startswith(s)][
            :4
        ]
        box(root, 480, 72, top=True, parts=[join(root.name, root.role), root.city])
        xs = [480 + (k - len(work) / 2) * 162 for k in range(len(work) + 1)]
        fork(480, 72 + h, xs, 173)
        for x, s in zip(xs, work):
            scope(x, 173, s)
        box(a, xs[-1], 173)
        members = [480 + (k - (len(team) - 1) / 2) * 152 for k in range(len(team))]
        fork(xs[-1], 173 + h, members, 307)
        for m, x in zip(team, members):
            box(m, x, 307)
    elif summary:
        count = len(groups)
        cols = max(1, math.ceil(count / max(1, math.ceil(count / 6))))
        rows = math.ceil(count / cols)
        dx = min(174, 912 / cols)
        y0 = 140 if rows <= 1 else 85
        box(root, 480, y0, top=True)
        y = y0 + 113
        xs = [480 + (j - (cols - 1) / 2) * dx for j in range(cols)]
        if rows <= 1:
            fork(480, y0 + h, xs if count else [], y)
            for (a, _), cx in zip(groups, xs):
                box(a, cx, y)
        else:
            bases = [cx - dx / 2 for cx in xs]
            fork(480, y0 + h, bases, y)
            for j, cx in enumerate(xs):
                items = groups[j::cols]
                line(bases[j], y, bases[j], y + (len(items) - 1) * 69 + h / 2)
                for z, (a, _) in enumerate(items):
                    cy = y + h / 2 + 69 * z
                    line(bases[j], cy, cx - w / 2, cy)
                    box(a, cx, cy - h / 2)
    elif len(groups) > 6:
        split = 2 * math.ceil(len(groups) / 4)
        box(root, 480, 42, top=True)
        for row, yy in [(groups[:split], 143), (groups[split:], 340)]:
            half = math.ceil(len(row) / 2)
            xs = [480 + (k - half + 0.5) * 152 for k in range(len(row))]
            fork(480, 42 + h if yy == 143 else 121, xs, yy, 121 if yy == 143 else 311)
            for (a, ch), cx in zip(row, xs):
                box(a, cx, yy)
                if ch:
                    line(cx, yy + h, cx, yy + 86)
                    box(ch[0], cx, yy + 86)
    else:
        spans = [span(ch) for a, ch in groups]
        rows = max([math.ceil(len(ch) / k) for (_, ch), k in zip(groups, spans)] + [0])
        dx = min(174, 912 / sum(spans))
        step = {8: 46, 7: 48, 6: 50}.get(rows, 54)
        y0 = {8: 16, 7: 28, 6: 42, 5: 59, 4: 70, 3: 82, 2: 92, 1: 102, 0: 115}[rows]
        gap = {8: 9, 7: 18, 6: 26}.get(rows, 34)
        y1 = y0 + h + gap
        y2 = y1 + h + gap
        box(root, 480, y0, top=True)
        centers = [
            480 + dx * (sum(spans[:j]) + k / 2 - sum(spans) / 2)
            for j, k in enumerate(spans)
        ]
        fork(480, y0 + h, centers, y1)
        for (a, ch), cx, k in zip(groups, centers, spans):
            box(a, cx, y1)
            stem(cx, y1 + h, ch, y2, step, k, dx, box)
    shown = {b["id"] for b in boxes}
    notes = [
        join(n.name or n.label, n.note.split("。")[0])
        for n in t.rows
        if n.id in shown and n.note.startswith(("直接汇报", "汇报线")) and n != root
    ]
    tip = "。".join(notes)
    if units(tip) > 64:
        tip = "其他汇报关系详见名册「直属上级」列。"
    if root == t.root:
        tip = "连线表示组织归属。"
    if labels:
        tip = "浅金色框表示职责范围。"

    if (
        assistants
        and root.name
        and assistants[0].state == "在职"
        and root.state == "在职"
    ):
        tip = join(assistants[0].name + "为" + root.name + "的直属助理。", tip)
    return {
        "title": title,
        "root": root.id,
        "boxes": boxes,
        "labels": labels,
        "lines": lines,
        "tip": tip,
        "page": i,
    }


COLORS = {
    "root": ("E9B001", None, "FFFFFF"),
    "scope": ("FFF6DC", "E3C677", "805411"),
    "major": ("DAE8F1", "A8BDCE", "163F58"),
    "assistant": ("E5F3EE", "71A892", "125643"),
    "unit": ("EFF4F9", "B9CBDF", "304863"),
    "job": ("F8FAFC", "C5D3E5", "344761"),
    "vac": ("E1FAE9", "57C88D", "13603F"),
    "pending": ("FFF3D5", "EDB64D", "875114"),
    "label": (None, None, "C38A00"),
    "footer": (None, None, "52677D"),
    "cover": (None, None, "474F57"),
}


def ppt(t, pages=None, *, covers=True):
    """Keep the existing chart API for paginated decks and integrations."""
    from org_pptx import render_pptx

    return render_pptx(
        chart(t) if pages is None else pages,
        cover_title=t.root.label + "组织架构图" if covers else None,
    )
