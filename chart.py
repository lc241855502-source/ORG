"""从一棵组织树生成分页图和可编辑的 PowerPoint。"""

import math
import unicodedata
from html import escape
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as E

from roster import BASE


def batches(items, size):
    for i in range(0, len(items), size):
        yield items[i : i + size]


def plan(t):
    pages = []

    def add(root, groups, summary=False):
        pages.append((root, groups, summary))

    def visit(node):
        kids = t.kids[node.id]
        if not kids:
            if node == t.root:
                add(node, [], True)
            return

        def sub(r):
            return t.kids[r.id]

        def flat(parent, items):
            for part in batches(items, 24):
                add(parent, [(r, []) for r in part], True)

        if not any(sub(r) for r in kids):
            flat(node, kids)
            return
        if node == t.root:
            for part in batches(kids, 6):
                add(
                    node,
                    [
                        (r, sub(r) if len(sub(r)) == 1 and not sub(sub(r)[0]) else [])
                        for r in part
                    ],
                )
            for r in kids:
                if sub(r) and (len(sub(r)) != 1 or sub(sub(r)[0])):
                    visit(r)
            return
        if len(kids) == 1 and sub(kids[0]) and any(sub(x) for x in sub(kids[0])):
            flat(node, kids)
            visit(kids[0])
            return
        if any(any(sub(a) for a in sub(r)) for r in kids) and (
            len(kids) <= 6 or sum(bool(sub(r)) for r in kids) <= len(kids) * 0.75
        ):
            flat(node, kids)
            for r in kids:
                if sub(r):
                    visit(r)
            return
        groups = []
        deeper = []
        for r in kids:
            children = sub(r)
            if len(children) > 25 or (
                len(children) > 6 and any(sub(x) for x in children)
            ):
                deeper.append(r)
                children = []
            else:
                deeper.extend(child for child in children if sub(child))
            groups.append((r, children))
        blocks = []
        for g in groups:
            cost = max(1, math.ceil(len(g[1]) / 5))
            if not blocks or blocks[-1][0] + cost > 6:
                blocks.append([0, []])
            blocks[-1][0] += cost
            blocks[-1][1].append(g)
        if len(blocks) > 1:
            flat(node, kids)
        for _, b in blocks:
            if len(blocks) == 1 or any(xs for _, xs in b):
                add(node, b)
        for a in deeper:
            visit(a)

    visit(t.root)
    return pages


def units(s):
    return sum(
        1
        if unicodedata.east_asian_width(ch) in "WFA"
        else (0.33 if ch == " " else 0.61)
        for ch in s
    )


def join(*parts):
    return "  ".join(v for v in parts if v)


def chart(t):
    pages = plan(t)
    positions = {}
    for i, (n, groups, summary) in enumerate(pages, 2):
        positions.setdefault(n.id, i)
        if not summary:
            for g, ch in groups:
                if ch:
                    positions.setdefault(g.id, i)
    result = []
    for i, (root, groups, summary) in enumerate(pages, 2):
        boxes = []
        lines = []

        def line(x, y, xx, yy):
            if abs(x - xx) + abs(y - yy) > 0.01:
                lines.append((x, y, xx, yy))

        def fork(cx, y, points, y2):
            if not points:
                return
            mid = (y + y2) / 2
            line(cx, y, cx, mid)
            line(min([cx] + points), mid, max([cx] + points), mid)
            for x in points:
                line(x, mid, x, y2)

        def box(r, x, y, w, h, size, top=False, has=False):
            # 组织显示原表参考编制。销售岗位保留区域或产品线标签。
            hc = "14+2" if str(r.hc) == "14+2残疾人" else r.hc
            cap = f"（{hc}）" if str(hc) != "" else ""
            flag = r.state if r.state in ("待离职", "待入职") else ""
            label = r.label + cap
            note = (
                f"第 {positions[r.id]} 页"
                if positions.get(r.id, i) > i and not has
                else ""
            )
            org = r.kind != "岗位"
            tag = (
                r.label
                if (
                    not org
                    and (
                        "-" not in r.label
                        and r.label not in [r.name, r.role]
                        and r.label not in r.role
                    )
                )
                else ""
            )
            if not r.role and not org:
                tag = tag or r.label
            if "兼东北区" in r.note:
                tag = join(tag, "兼东北区负责人")
            if org:
                parts = [label, join(r.name, r.role), join(r.city, flag, note)]
                if units(parts[1]) > 14:
                    parts = [
                        label,
                        r.name + "  " + r.role.split(" / ")[0],
                        join(*r.role.split(" / ")[1:], r.city, flag, note),
                    ]
            elif tag:
                parts = [
                    join(r.name, r.role),
                    join(tag, r.city if r.city not in tag else "", flag, note),
                ]
            else:
                parts = [join(r.name, r.role), join(r.city, flag, note)]
            if not org and units(parts[0]) > 11 and r.role:
                parts = [r.name, r.role, *parts[1:]]
            if "兼东北区" in r.note and not org:
                parts = [
                    join(r.name, r.role),
                    r.label,
                    join("兼东北区负责人", r.city, flag),
                ]
            parts = [s for s in parts if s]
            style = (
                "root"
                if top
                else (
                    "vac"
                    if r.state == "空缺"
                    else ("pending" if flag else ("unit" if org else "job"))
                )
            )
            if top:
                parts = (
                    [parts[0], join(*parts[1:])]
                    if len(parts) > 1 and units(join(*parts[1:])) <= 17
                    else parts
                )
            fs = min(size, h / (len(parts) * 1.32))
            tx = []
            for j, s in enumerate(parts):
                px = min(
                    fs if j == 0 else fs * 0.93, (w - 10) / max(1, units(s) * 1.055)
                )
                tx.append((s, round(px, 2), j == 0))
            boxes.append(dict(id=r.id, style=style, x=x - w / 2, y=y, w=w, h=h, tx=tx))

        title = "集团组织架构" if root == t.root else root.label
        siblings = [j for j, (a, b, c) in enumerate(pages, 2) if a == root and not c]
        if len(siblings) > 1 and i in siblings:
            title += f"   {siblings.index(i) + 1} / {len(siblings)}"
        if summary and not root == t.root and siblings:
            title += "总览"
        tip = ""
        if root == t.root:
            tip = "括号内为参考编制。连线表示组织归属，部分事业部仅有负责人资料。"
        elif root.label == "总经理室" and "虚线汇报" in root.note:
            tip = "人力资源、资讯管理和财务负责人另向总经理虚线汇报。"
        else:
            notes = []
            for member in t.rows:
                if not t.paths[member.id].startswith(t.paths[root.id] + " > "):
                    continue
                if not (
                    member.note.startswith("汇报线")
                    or member.note.startswith("直接汇报")
                ):
                    continue
                if t.by[member.parent].id != root.id and not any(
                    g.id == member.parent and ch for g, ch in groups
                ):
                    continue
                notes.append((member.name or member.label) + "  " + member.note)
            if notes:
                tip = "。".join(notes)
            if units(tip) > 62:
                tip = "部分岗位有额外汇报关系，详见名册备注。"
        if summary:
            count = len(groups)
            cols = (
                count if count <= 6 else min(6, math.ceil(count / math.ceil(count / 6)))
            )
            nrows = math.ceil(count / max(1, cols))
            rh = 72 if nrows < 4 else 64
            y0 = 120 if nrows <= 2 else 76
            y1 = y0 + 115 if nrows <= 2 else y0 + 96
            box(root, 480, y0, 250, 62, 17, True)
            if count:
                sw = min(896 / cols, 235)
                xs = [480 + (j - (cols - 1) / 2) * sw for j in range(cols)]
                if nrows == 1:
                    fork(480, y0 + 62, xs, y1)
                    for (r, _), x in zip(groups, xs):
                        box(r, x, y1, sw - 14, rh, 15)
                else:
                    starts = [x - sw / 2 + 4 for x in xs]
                    fork(480, y0 + 62, starts, y1)
                    for c, base in enumerate(starts):
                        items = groups[c * nrows : (c + 1) * nrows]
                        if not items:
                            continue
                        step = rh + 12
                        line(base, y1, base, y1 + (len(items) - 1) * step + rh / 2)
                        for j, (r, _) in enumerate(items):
                            y = y1 + j * step
                            line(base, y + rh / 2, base + 12, y + rh / 2)
                            box(r, base + 12 + (sw - 24) / 2, y, sw - 24, rh, 14.5)
        else:
            spans = [max(1, math.ceil(len(ch) / 5)) for r, ch in groups]
            maxrows = max(
                [math.ceil(len(ch) / span) for (_, ch), span in zip(groups, spans)]
                + [0]
            )
            sw = min(912 / sum(spans), 260)
            y0 = {0: 115, 1: 100, 2: 87, 3: 73, 4: 53, 5: 32}[maxrows]
            if root == t.root:
                y0 = 93
            y1 = y0 + (110 if maxrows < 3 else 92 if maxrows < 5 else 79)
            gh = 76 if maxrows < 3 else 66 if maxrows < 5 else 59
            top_h = 60 if maxrows < 5 else 55
            box(root, 480, y0, 262, top_h, 17, True)
            x0 = 480 - sum(spans) * sw / 2
            centers = [
                x0 + sw * (sum(spans[:j]) + span / 2) for j, span in enumerate(spans)
            ]
            fork(480, y0 + top_h, centers, y1)
            for (r, ch), cx, span in zip(groups, centers, spans):
                gw = min(span * sw - 14, 242)
                box(r, cx, y1, gw, gh, 15 if sw >= 175 else 14, has=bool(ch))
                if not ch:
                    continue
                start = y1 + gh
                y2 = start + (42 if maxrows <= 2 else 25 if maxrows < 5 else 18)
                height = min(
                    72 if maxrows <= 2 else 62, (480 - y2 - 7 * (maxrows - 1)) / maxrows
                )
                if len(ch) == 1:
                    line(cx, start, cx, y2)
                    box(ch[0], cx, y2, gw, height, 14)
                    continue
                # 每两列共用一根竖线，分支在框外结束。
                rows = math.ceil(len(ch) / span)
                points = []
                for c in range(0, span, 2):
                    left = cx - sw * span / 2 + sw * c
                    twin = c + 1 < span
                    stem = left + sw if twin else left + 6
                    points.append(stem)
                    pack = ch[c * rows : min(c + 2, span) * rows]
                    step = height + 7
                    last = math.ceil(len(pack) / (2 if twin else 1)) - 1
                    line(stem, y2, stem, y2 + last * step + height / 2)
                    for j, a in enumerate(pack):
                        y = y2 + (j // (2 if twin else 1)) * step
                        sign = -1 if twin and j % 2 == 0 else 1
                        leftedge = stem + sign * 10
                        bw = sw - (22 if twin else 24)
                        line(stem, y + height / 2, leftedge, y + height / 2)
                        box(
                            a,
                            leftedge + sign * bw / 2,
                            y,
                            bw,
                            height,
                            14 if sw >= 166 else 13,
                        )
                fork(cx, start, points, y2)
        result.append(
            dict(title=title, root=root.id, boxes=boxes, lines=lines, tip=tip, page=i)
        )
    assert {b["id"] for p in result for b in p["boxes"]} == set(t.by)
    return result


COLORS = {
    "root": ("E9B001", None, "FFFFFF"),
    "unit": ("EFF4F9", "B9CBDF", "304863"),
    "job": ("F8FAFC", "C5D3E5", "344761"),
    "vac": ("E1FAE9", "57C88D", "13603F"),
    "pending": ("FFF3D5", "EDB64D", "875114"),
    "label": (None, None, "C38A00"),
    "footer": (None, None, "52677D"),
    "cover": (None, None, "474F57"),
}
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def em(x):
    return round(x * 9525)


def solid(c):
    return f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>' if c else "<a:noFill/>"


def transform(x, y, w, h):
    return f'<a:xfrm><a:off x="{em(x)}" y="{em(y)}"/><a:ext cx="{em(w)}" cy="{em(h)}"/></a:xfrm>'


def shape(num, x, y, w, h, tx, style, id="", align="ctr"):
    fill, stroke, ink = COLORS[style]
    paras = ""
    for text, fs, b in tx:
        paras += f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr><a:r><a:rPr lang="zh-CN" sz="{round(fs * 75)}" b="{int(b)}">{solid(ink)}<a:latin typeface="Microsoft YaHei"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>{escape(text)}</a:t></a:r></a:p>'
    return f'<p:sp><p:nvSpPr><p:cNvPr id="{num}" name="{escape(id or style)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{transform(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{solid(fill)}<a:ln w="10160">{solid(stroke)}</a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody></p:sp>'


def connection(num, x, y, u, v):
    return f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{num}" name="连线 {num}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>{transform(min(x, u), min(y, v), abs(x - u), abs(y - v))}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="10500">{solid("B4C0CA")}</a:ln></p:spPr></p:cxnSp>'


def ppt(t, pages=None):
    if pages is None:
        pages = chart(t)
    buf = BytesIO()

    def xml(x):
        return E.tostring(x, encoding="UTF-8", xml_declaration=True)

    with (
        ZipFile(BASE / "assets" / "theme.pptx") as src,
        ZipFile(buf, "w", ZIP_DEFLATED) as dst,
    ):
        pres = "ppt/presentation.xml"
        rels = "ppt/_rels/presentation.xml.rels"
        types = "[Content_Types].xml"
        for path in src.namelist():
            if path in [pres, rels, types] or path.startswith(
                ("ppt/slides/", "ppt/notesSlides/")
            ):
                continue
            dst.writestr(path, src.read(path))
        pr, rr, tt = [E.fromstring(src.read(k)) for k in [pres, rels, types]]
        ids = pr.find("{" + P + "}sldIdLst")
        ids.clear()
        for el in list(rr):
            if el.get("Type").endswith("/slide"):
                rr.remove(el)
        for el in list(tt):
            if el.get("PartName", "").startswith(("/ppt/slides/", "/ppt/notesSlides/")):
                tt.remove(el)
        for i, p in enumerate([None] + pages + [None], 1):
            k = 1 if i == 1 else (2 if p else 3)
            file = f"ppt/slides/slide{i}.xml"
            E.SubElement(
                ids,
                "{" + P + "}sldId",
                {"id": str(255 + i), "{" + R + "}id": "rSlide" + str(i)},
            )
            E.SubElement(
                rr,
                rr[0].tag,
                Id="rSlide" + str(i),
                Type=R + "/slide",
                Target="/" + file,
            )
            E.SubElement(
                tt,
                "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
                PartName="/" + file,
                ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
            )
            rel = E.fromstring(src.read(f"ppt/slides/_rels/slide{k}.xml.rels"))
            for el in list(rel):
                if el.get("Type").endswith("/notesSlide"):
                    rel.remove(el)
            dst.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", xml(rel))
            slide = E.fromstring(src.read(f"ppt/slides/slide{k}.xml"))
            tree = slide.find(".//{" + P + "}spTree")
            for el in slide.findall(".//{" + P + "}extLst"):
                el.getparent().remove(el)
            items = []
            if i == 1:
                items.append(
                    shape(
                        4,
                        120,
                        216,
                        720,
                        104,
                        [(t.root.label + "组织架构图", 38, 1), ("Org Chart", 25, 1)],
                        "cover",
                    )
                )
            if p:
                items.append(
                    shape(
                        3,
                        638,
                        15,
                        282,
                        40,
                        [(p["title"], min(19, 268 / units(p["title"])), 1)],
                        "label",
                        align="r",
                    )
                )
                items.append(
                    shape(
                        4,
                        38,
                        482,
                        790,
                        25,
                        [
                            (
                                p["tip"] or "括号内为参考编制。TBH 和 TBH-P 表示空缺。",
                                11.4,
                                0,
                            )
                        ],
                        "footer",
                        align="l",
                    )
                )
                items.append(
                    shape(
                        5,
                        835,
                        482,
                        85,
                        25,
                        [(f"{i:02d} / {len(pages) + 2:02d}", 12, 1)],
                        "footer",
                        align="r",
                    )
                )
                items.extend(connection(j, *ln) for j, ln in enumerate(p["lines"], 10))
                items.extend(shape(j, **b) for j, b in enumerate(p["boxes"], 1000))
            wrapper = E.fromstring(
                (f'<x xmlns:p="{P}" xmlns:a="{A}">' + "".join(items) + "</x>").encode()
            )
            tree.extend(wrapper)
            dst.writestr(file, xml(slide))
        for path, obj in [(pres, pr), (rels, rr), (types, tt)]:
            dst.writestr(path, xml(obj))
    return buf.getvalue()
