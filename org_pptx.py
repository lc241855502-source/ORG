"""Editable PowerPoint export shared by the detail and department views."""

from html import escape
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as E

from chart import COLORS, units
from roster import BASE


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def em(x):
    return round(x * 9525)


def solid(c):
    return f'<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>' if c else "<a:noFill/>"


def transform(x, y, w, h):
    return f'<a:xfrm><a:off x="{em(x)}" y="{em(y)}"/><a:ext cx="{em(w)}" cy="{em(h)}"/></a:xfrm>'


def shape(num, x, y, w, h, tx, style, id="", align="ctr", stroke_scale=1):
    fill, stroke, ink = COLORS[style]
    paras = ""
    for text, fs, b in tx:
        paras += f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr><a:r><a:rPr lang="zh-CN" sz="{round(fs * 75)}" b="{int(b)}">{solid(ink)}<a:latin typeface="Microsoft YaHei"/><a:ea typeface="微软雅黑"/></a:rPr><a:t>{escape(text)}</a:t></a:r></a:p>'
    return f'<p:sp><p:nvSpPr><p:cNvPr id="{num}" name="{escape(id or style)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{transform(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{solid(fill)}<a:ln w="{round(10160 * stroke_scale)}">{solid(stroke)}</a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody></p:sp>'


def connection(num, x, y, u, v, stroke_scale=1):
    return f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{num}" name="连线 {num}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>{transform(min(x, u), min(y, v), abs(x - u), abs(y - v))}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="{round(10500 * stroke_scale)}">{solid("92A8BB")}</a:ln></p:spPr></p:cxnSp>'


def render_pptx(pages, *, cover_title=None):
    """Render only the supplied pages unless a title and closing slide are requested."""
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
        slides = [None, *pages, None] if cover_title is not None else pages
        for i, p in enumerate(slides, 1):
            k = 2 if p else (1 if i == 1 else 3)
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
            if not p and i == 1:
                items.append(
                    shape(
                        4,
                        120,
                        216,
                        720,
                        104,
                        [(cover_title, 38, 1), ("Org Chart", 25, 1)],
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
                                p["tip"],
                                11.4,
                                0,
                            )
                        ],
                        "footer",
                        align="l",
                    )
                )
                scale = p.get("stroke", 1)
                items.extend(
                    connection(j, *ln, stroke_scale=scale)
                    for j, ln in enumerate(p["lines"], 10)
                )
                items.extend(
                    shape(j, **b, stroke_scale=scale)
                    for j, b in enumerate(
                        p["boxes"] + p.get("labels", []),
                        max(1000, len(p["lines"]) + 11),
                    )
                )
            wrapper = E.fromstring(
                (f'<x xmlns:p="{P}" xmlns:a="{A}">' + "".join(items) + "</x>").encode()
            )
            tree.extend(wrapper)
            dst.writestr(file, xml(slide))
        for path, obj in [(pres, pr), (rels, rr), (types, tt)]:
            dst.writestr(path, xml(obj))
    return buf.getvalue()
