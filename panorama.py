"""Automatically fit one complete organizational subtree on a single slide."""

from dataclasses import dataclass
from math import ceil, sqrt

from chart import BOX_SIZE, aide, duties, join, units
from roster import Node, manager


def departments(t):
    """Main deck covers departments and divisions. Teams remain individually selectable."""
    roots = [r for r in t.rows if r.kind in ("部门", "事业部") and r != t.root]
    return roots or [t.root]


def _assistant(n):
    return n.kind == "岗位" and (aide(n) or n.role.endswith("秘书"))


@dataclass
class Block:
    node: Node
    width: float = 1
    height: float = 1
    bands: tuple = ()
    side: tuple = ()


@dataclass
class Band:
    children: list

    def __post_init__(self):
        self.height = sum(b.height for b in self.children)
        # Leave a separate gutter for an outer reporting line next to nested teams.
        self.indent = (
            0.14
            if len(self.children) > 1 and any(b.bands for b in self.children)
            else 0
        )
        self.width = max(b.width for b in self.children) + self.indent


def _measure(t, root):
    """Compare row budgets. Each candidate keeps a whole branch inside its own columns."""
    count = 0
    staff = 0
    depth = 0
    branches = {}

    def visit(r, level):
        nonlocal count, staff, depth
        count += 1
        staff += int(r.state == "在职")
        depth = max(depth, level)
        children = t.kids[r.id]
        scopes = [
            Node("", "", "", "组织", term, "", "", "职责")
            for term in duties(r).split("、")
            if term and not any(c.label.startswith(term) for c in children)
        ]
        branches[r.id] = scopes + children
        for child in children:
            visit(child, level + 1)

    visit(root, 1)

    # Line up comparable region lists under parallel functions when there
    # is space for each region to occupy a separate column.
    units = [c for c in branches[root.id] if c.kind != "岗位"]
    regions = [c for unit in units for c in branches.get(unit.id, [])]
    align = (
        {unit.id for unit in units}
        if len(units) >= 2
        and 2 <= len(regions) <= 10
        and all(c.kind == "处/组" for c in regions)
        and all(branches.get(unit.id) for unit in units)
        else set()
    )

    def arrange(n, budget, top=False):
        children = branches.get(n.id, [])
        if not children:
            return Block(n)
        side = []
        if top or (n.label == "总经理室" and " CEO层级" in t.root.note):
            side = [r for r in children if _assistant(r) and not t.kids[r.id]][:2]
            children = [r for r in children if r not in side]
        head = 1.2 + len(side)
        room = max(1, budget - head)
        blocks = [arrange(r, room) for r in children]
        bands = []
        pending = []

        def flush():
            if not pending:
                return
            # A flat team can use several columns. Keep each column balanced.
            if all(not b.bands for b in pending):
                cols = ceil(len(pending) / max(1, int(room)))
                if top and len(pending) == len(blocks):
                    cols = max(
                        cols, min(6, ceil(len(pending) / ceil(len(pending) / 6)))
                    )
                bands.extend(Band(pending[i::cols]) for i in range(cols))
            else:
                band = []
                used = 0
                for child in pending:
                    if band and used + child.height > room:
                        bands.append(Band(band))
                        band = []
                        used = 0
                    band.append(child)
                    used += child.height
                if band:
                    bands.append(Band(band))
            pending.clear()

        flat = all(not b.bands for b in blocks)
        for b in blocks:
            # Keep peer departments aligned. Stack narrow subteams for deeper trees.
            if (
                n.id in align
                or (top or (n.label == "总经理室" and " CEO层级" in t.root.note))
                and not flat
                and (b.bands or b.node.kind != "岗位")
                and len(blocks) <= 16
                or b.width > 1.15
                or b.height > room * 0.7
                and b.bands
            ):
                flush()
                bands.append(Band([b]))
            else:
                pending.append(b)
        flush()
        w = sum(b.width for b in bands)
        h = max((b.height for b in bands), default=0)
        return Block(
            n, max(w, 1), head + h if h else head - 0.2, tuple(bands), tuple(side)
        )

    best = None
    for limit in range(2, max(9, ceil(2.5 * sqrt(count) + 1.5 * depth) + 2)):
        layout = arrange(root, float(limit), top=True)
        dx = min(174, 932 / layout.width)
        dy = min(98, 460 / (layout.height - 0.15))
        # Reserve the logo and title for the top row even on large overviews.
        y0 = max(19, 57 - dy)
        dy = min(dy, (480 - y0) / (layout.height - 0.15))
        width = min(BOX_SIZE[0], dx * 0.88)
        height = min(BOX_SIZE[1], dy * 0.85, width * 0.405)
        # Once all boxes fit at their cap, spread the branches across spare space.
        score = (
            min(width / 82, height / 32)
            + 0.18 * (width / 82 + height / 32)
            - 0.002 * abs(layout.width - layout.height * 0.84)
        )
        if not best or score > best[0]:
            best = (score, layout, dx, dy, width, height, y0)
    _, layout, dx, dy, w, h, y0 = best
    # Keep narrow but tall branches legible and short trees centred.
    dy = min(dy, 2.55 * h)
    y0 = max(y0, 57 - dy, (494 - (layout.height - 1) * dy - h) / 2)
    return layout, dx, dy, w, h, y0, count, staff


def _text(t, n, root, w, h):
    compact = h < 40 or w < 116
    flag = n.state if n.state in ("待入职", "待离职") else ""
    if n.kind == "岗位":
        parts = (
            [join(n.name, n.city), join(n.role or n.label, flag)]
            if compact and not _assistant(n)
            else [join(n.name, n.role or n.label), join(n.city, flag)]
        )
        if not compact and units(parts[0]) > 10.4:
            parts = [n.name, n.role or n.label, join(n.city, flag)]
    elif n.kind == "职责":
        parts = [n.label]
    else:
        who = join(n.name, n.role)
        if not who and not t.root.note.startswith("年度名册 "):
            bosses = {manager(c.note) for c in t.kids[n.id]}
            if "主管待定" in n.note:
                who = "主管待定"
            elif len(bosses) == 1 and "" not in bosses:
                who = next(iter(bosses)) + "直管"
        if compact:
            if n.name and n != root:
                who = join(n.name, n.city)
            parts = [n.label, join(who, flag)]
        else:
            parts = [n.label, who, join(n.city, flag)]
    parts = [s for s in parts if s]
    sizes = (
        (min(10.3, w * 0.128, h * 0.327), min(9.4, w * 0.116, h * 0.30))
        if compact
        else (11.8, 10.8, 10)
    )
    return [
        (s, round(min(sizes[j], 0.958 * w / max(1, units(s))), 2), j == 0)
        for j, s in enumerate(parts)
    ]


def panorama(t, key):
    """A single page includes the selected node and every descendant exactly once."""
    root = t.by[key]
    plan, dx, dy, w, h, y0, count, staff = _measure(t, root)
    boxes = []
    labels = []
    lines = []

    def line(x, y, X, Y):
        if abs(x - X) + abs(y - Y) > 0.001:
            lines.append((x, y, X, Y))

    def place(n, x, y, level):
        style = (
            "root"
            if level == 0
            else "scope"
            if n.kind == "职责"
            else "vac"
            if n.state == "空缺"
            else "pending"
            if n.state in ("待入职", "待离职")
            else "assistant"
            if _assistant(n)
            else "job"
            if n.kind == "岗位"
            else "major"
            if level == 1
            else "unit"
        )
        item = dict(x=x - w / 2, y=y, w=w, h=h, style=style, tx=_text(t, n, root, w, h))
        if n.kind == "职责":
            labels.append(item)
        else:
            boxes.append(dict(item, id=n.id))

    def draw(block, x, y, level):
        place(block.node, x, y, level)
        for i, n in enumerate(block.side, 1):
            sy = y + dy * i
            sx = x + 1.32 * dx
            line(x, sy + h / 2, sx - w / 2, sy + h / 2)
            place(n, sx, sy, level + 1)
        bands = block.bands
        if not bands:
            if block.side:
                line(x, y + h, x, y + len(block.side) * dy + h / 2)
            return
        top = y + (1.2 + len(block.side)) * dy
        rail = (y + h + len(block.side) * dy + top) / 2
        line(x, y + h, x, rail)
        left = x - block.width * dx / 2
        anchors = [x]
        twin = (
            len(bands) == 2
            and all(all(not c.bands for c in b.children) for b in bands)
            and any(len(b.children) > 1 for b in bands)
        )
        for b in bands:
            cx = left + (b.width + b.indent) * dx / 2
            if len(b.children) == 1 and not twin:
                anchors.append(cx)
                line(cx, rail, cx, top)
                draw(b.children[0], cx, top, level + 1)
            else:
                spine = x if twin else left
                anchors.append(spine)
                ychild = top
                for child in b.children:
                    edge = cx + w / 2 if cx < spine else cx - w / 2
                    line(spine, ychild + h / 2, edge, ychild + h / 2)
                    draw(child, cx, ychild, level + 1)
                    mid = ychild + h / 2
                    ychild += child.height * dy
                if not twin or b is bands[0]:
                    line(spine, rail, spine, mid)
            left += b.width * dx
        line(min(anchors), rail, max(anchors), rail)

    draw(plan, 480, y0, 0)
    assert count == len(boxes) == len({b["id"] for b in boxes})
    tip = f"在职 {staff} 人"
    if root.name and root.state == "在职":
        tip += "（含负责人）"
    aides = [a.name for a in plan.side if a.name and a.state == "在职"]
    if aides:
        tip += (
            "。"
            + "、".join(aides)
            + "直属"
            + (root.name if root.state == "在职" and root.name else root.label)
        )
    if labels:
        tip += "。浅金色框表示职责范围"
    tip += "。"
    return dict(
        root=key,
        title=root.label + "组织架构",
        tip=tip,
        boxes=boxes,
        labels=labels,
        lines=lines,
        staff=staff,
        stroke=min(1, w / 81, h / 31),
    )


def panoramas(t):
    return [panorama(t, r.id) for r in departments(t)]
