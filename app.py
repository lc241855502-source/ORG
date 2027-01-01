"""科林集团组织架构维护工具。启动命令见使用说明。"""

import base64
import re
import hashlib
import uuid
from collections import Counter
from datetime import datetime, timedelta, timezone
from functools import partial
from html import escape
from zipfile import ZipFile

import streamlit as st
import roster

from changes import CANCEL, cancellation_targets, change, destinations, parse
from chart import COLORS, ppt, units
from annual import ACTIVE, counts, expanded, normalize, reference, year
from annual_chart import annual_pages, details, overview, page_for
from org_pptx import render_pptx
from panorama import departments, panoramas
from persistence import commit, confirmation, start
from roster import BASE, TEMPLATE, manager, read, workbook

st.set_page_config(page_title="科林集团 · 组织架构", layout="wide")
st.markdown(
    """<style>
.block-container{max-width:1300px;padding-top:3.2rem;padding-bottom:3rem}
header[data-testid=stHeader]{background:transparent}
h1,h2,h3{letter-spacing:0!important}
div[data-testid="stMetricValue"]{font-size:1.85rem;font-weight:600;color:#25435a}
div[data-testid="stMetricLabel"] p{color:#586a78}
div[data-testid="stSidebar"]{background:#f3f6f8}
.stApp{color:#203c50}
</style>""",
    unsafe_allow_html=True,
)
ss = st.session_state


def version():
    return datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S.%f")


def export(t):
    pages = details(t)
    return workbook(t), ppt(t, pages), pages


def save(t, expected, msg, focus=""):
    t = normalize(t)
    x, p, pages = export(t)
    if read(x).rows != t.rows:
        raise ValueError("名册回读不一致，请检查格式。")
    if ss.current != expected:
        st.error("当前版本已变更，请重新核对。")
        st.stop()
    page = next(
        (
            p["page"]
            for p in reversed(pages)
            if any(b["id"] == focus for b in p["boxes"])
        ),
        2,
    )
    action = (
        "正式名册已加密保存。" if "vault_key" in ss else "本次修改尚未保存为正式名册。"
    )
    commit(
        dict(
            current=version(),
            tree=t,
            x=x,
            p=p,
            pages=pages,
            focus=page,
            alert=msg
            + " "
            + action
            + " 已生成 Excel 和 PPT，可切换到「查看架构图」核对。",
            example=False if not focus else ss.example,
        )
    )


_viewer = st.components.v2.component(
    "org_panorama",
    html='<div class="pano"></div>',
    js=(BASE / "panorama_view.js").read_text(encoding="utf-8"),
)


def svg(p, width=3840):
    scale = p.get("stroke", 1)
    title_size = min(19, 268 / units(p["title"]))
    with ZipFile(BASE / "assets" / "theme.pptx") as z:
        bg = base64.b64encode(z.read("ppt/media/image2.jpeg")).decode("ascii")
    items = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{width * 9 // 16}" viewBox="0 0 960 540" style="background:white;font-family:Microsoft YaHei,Noto Sans CJK SC,sans-serif"><image href="data:image/jpeg;base64,{bg}" width="960" height="540"/>',
        f'<text x="920" y="42" font-size="{title_size}" font-weight="bold" text-anchor="end" fill="#b67c00">{escape(p["title"])}</text>',
    ]
    for a, b, c, d in p["lines"]:
        items.append(
            f'<line x1="{a}" y1="{b}" x2="{c}" y2="{d}" stroke="#92a8bb" stroke-width="{scale}"/>'
        )
    for box in p["boxes"] + p.get("labels", []):
        x, y, w, h, tx = [box[k] for k in ("x", "y", "w", "h", "tx")]
        bg, edge, ink = COLORS[box["style"]]
        items.append(
            f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="#{bg}" stroke="#{edge or bg}" stroke-width="{scale}"/>'
        )
        pos = y + (h - sum(v[1] * 1.22 for v in tx)) / 2
        for label, size, bold in tx:
            items.append(
                f'<text x="{x + w / 2}" y="{pos + size}" text-anchor="middle" font-size="{size}" font-weight="{700 if bold else 400}" fill="#{ink}">{escape(label)}</text>'
            )
            pos += size * 1.22
    items.append(
        f'<text x="36" y="499" font-size="11" fill="#52677D">{escape(p["tip"])}</text></svg>'
    )
    return "".join(items).encode()


def image_src(data):
    return "data:image/svg+xml;base64," + base64.b64encode(data).decode()


def department_deck(t):
    # Streamlit runs deferred downloads outside the script thread. Bind the
    # displayed roster at render time, and never read session state here.
    return render_pptx(annual_pages(t) if year(t) else panoramas(t))


def show_panorama(t, department_ids):
    options = (
        ([t.root.id] if year(t) else [])
        + list(department_ids)
        + [
            n.id
            for n in t.rows
            if n.id not in department_ids
            and not (year(t) and n == t.root)
            and (n.kind != "岗位" or t.kids[n.id])
        ]
    )
    preferred = next(
        (k for k in department_ids if t.by[k].label == "客户服务部"), options[0]
    )
    if year(t):
        preferred = t.root.id
    if ss.get("focus", 2) > 2 and ss.focus - 2 < len(ss.pages):
        preferred = ss.pages[ss.focus - 2]["root"]

    frequencies = Counter(t.by[k].label for k in options)

    def option(k):
        n = t.by[k]
        if year(t) and n == t.root:
            return "集团总览"
        if frequencies[n.label] == 1:
            return n.label
        return f"{n.label}　·　{t.paths[k].rsplit(' > ', 1)[0]}　({k})"

    selected = st.selectbox(
        "选择部门、区域或小组",
        options,
        format_func=option,
        index=options.index(preferred) if preferred in options else 0,
        key="department_select",
        help="可输入名称搜索。选择上级部门时，图中包括下属部门、组别和人员。",
    )
    if year(t) and selected == t.root.id:
        full = st.checkbox("展开所有部门和人员", value=False, key="expand_group")
        page = page_for(t, selected) if full else overview(t)
    else:
        page = page_for(t, selected)
    title = page["title"]
    width = 5760 if len(page["boxes"]) > 110 else 3840
    image = svg(page, width)
    _viewer(
        data={
            "title": title,
            "caption": (
                f"{t.by[selected].label}　·　在岗 {page['staff']} 人　·　{page['hc']} HC"
                if year(t)
                else f"{t.by[selected].label}　·　在职 {page['staff']} 人"
            ),
            "src": image_src(image),
            "revision": ss.current + "_" + selected + "_" + str(len(page["boxes"])),
            "width": width,
        },
        key="panorama_canvas",
    )
    left, right = st.columns(2)
    left.download_button(
        "下载当前全景 PPT",
        partial(render_pptx, [page]),
        title + ".pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        on_click="ignore",
        width="stretch",
    )
    right.download_button(
        "下载矢量图 SVG",
        image,
        title + ".svg",
        mime="image/svg+xml",
        on_click="ignore",
        width="stretch",
    )
    st.caption(
        "组织框显示在岗人数和 HC，含全部下属。兼任只在主岗计数，招聘和待定岗只计 HC。双击可放大。"
        if year(t)
        else "双击放大，拖动查看。金色框为当前部门，浅绿色侧框为直属助理或秘书。人数含本部门和全部下属的在职人员。"
    )


# Streamlit Cloud can refresh the entry point before cached helpers.
# Never fall back to a previous-year sheet during a rolling update.
if not hasattr(roster, "read_plan") or "实占" not in counts([]):
    st.warning(
        "名册模块正在更新，请稍后刷新。如仍看到此提示，请管理员在 Streamlit 中选择 Reboot app。"
    )
    st.stop()

start(export)
if "tree" not in ss:
    st.title("科林集团组织架构管理")
    st.write(
        "上传名册后，即可预览架构图、登记入职、离职或岗位取消，并生成新版 Excel 和 PowerPoint。"
    )
    if ss.get("temporary"):
        st.warning("浏览器存储不可用，仅本次会话有效，请下载备份。")
    elif ss.mode == "browser":
        st.info(
            "本机保存模式。当前浏览器没有找到已保存的名册。换过电脑或浏览器时，请先回到原浏览器检查。"
        )
        st.caption(
            "文件由 Streamlit 服务器处理。确认保存后仅在本浏览器可用。跨电脑同步需管理员先在 Streamlit Secrets 配置私有仓库。"
        )
    else:
        st.info(
            "已连接私有仓库。请上传最新 Excel，核对后点击「确认并加密保存到云端」。"
        )
        if st.button("返回云端迁移选项"):
            ss.pop("import_excel", None)
            st.rerun()
    st.caption(
        "支持九列名册及含四级部门、角色的年度名册。同一文件含多个年份时，默认读取最新年度。"
    )
    incoming = st.file_uploader(
        "选择人员名册、旧版名册或原路径版 Excel", type=["xlsx"], key="start_upload"
    )
    with st.container(horizontal=True):
        example = st.button("试用虚构示例", disabled=incoming is not None)
        try_annual = st.button("试用年度名册示例", disabled=incoming is not None)
    example = example or try_annual
    if incoming is not None or example:
        try:
            if try_annual:
                from annual import demo_plan

                initial = read(demo_plan())
            else:
                initial = read(
                    incoming.getvalue()
                    if incoming is not None
                    else TEMPLATE.read_bytes()
                )
            x, p, pages = export(initial)
            if read(x).rows != initial.rows:
                raise ValueError("名册回读不一致，请核对格式。")
        except ValueError as exc:
            st.error(str(exc))
            st.stop()
        except Exception:
            st.error("不能读取该文件，请确认使用的是未加密的标准名册或原路径版 xlsx。")
            st.stop()
        ss.current = version()
        ss.history = {ss.current: x}
        ss.tree = initial
        ss.x, ss.p, ss.pages = x, p, pages
        ss.example = example
        st.rerun()
    st.stop()
v = ss.current
t = ss.tree
department_ids = {n.id: n for n in departments(t)}
period = year(t)
prefix = (
    "科林集团_" + period + ("年" if period.isdigit() else "") if period else "科林集团"
)


def plan_info(tree):
    metrics = counts(tree.rows)
    st.write(
        f"**{year(tree)} 组织规划**　{len(departments(tree))} 个部门，{metrics['记录']} 条记录"
    )
    if expanded(tree):
        st.caption(
            "部门按名册中首次出现的顺序排列。角色显示在姓名后，职务和工作地单独显示。"
        )
    for col, key, label in zip(
        st.columns(5),
        ["HC", "实占", "空缺", "人选待定", "兼任合计"],
        ["暂计 HC", "在岗人数", "招聘岗位", "人选待定", "兼任不占额外 HC"],
    ):
        col.metric(label, metrics[key])
    st.caption(
        "在岗人数按占编岗位汇总，含待离职。兼任只计主岗，多岗待核暂分别占编。同名员工按独立岗位计算。"
    )
    if reference(tree):
        st.caption(
            "按一级、二级、三级部门绘图。组别和直属上级来自原名册，仅作核对。负责人按职务及部门内的汇报信息展示，请核实新任命。"
        )
    if metrics["多岗待核"] or metrics["兼任待核"]:
        with st.expander("核对兼任和多岗安排"):
            st.write(
                "兼任待核暂不重复计编，多岗待核按每个岗位计编。人选待定每行计一个 HC。可在下载的九列表中修改状态后重新导入。"
            )
            st.dataframe(
                [
                    {
                        "姓名": r.name,
                        "部门": tree.paths[r.parent],
                        "状态": r.state,
                        "计入 HC": int(r.state == "多岗待核"),
                    }
                    for r in tree.rows
                    if r.state in ("多岗待核", "兼任待核")
                ],
                hide_index=True,
                width="stretch",
            )


with st.sidebar:
    st.markdown("### 科林集团")
    st.caption("当前数据版本")
    st.write(v[:19] + "（北京时间）")
    st.download_button(
        "下载 Excel 名册",
        ss.x,
        prefix
        + ("人员名册_四级角色版.xlsx" if expanded(t) else "人员名册_九列版.xlsx"),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
        type="primary",
        on_click="ignore",
    )
    st.download_button(
        "下载全部部门全景 PPT",
        partial(department_deck, t),
        prefix + "_各部门全景图.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        width="stretch",
        on_click="ignore",
    )
    st.caption(
        f"集团总览 1 页，部门全景 {len(department_ids)} 页。"
        if period
        else f"共 {len(department_ids)} 页，每个部门或事业部一页。"
    )
    st.download_button(
        "下载分页明细 PPT",
        ss.p,
        prefix + "组织架构图.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        width="stretch",
        on_click="ignore",
    )
    st.divider()
    st.markdown("#### 本次会话的版本")
    ver = st.selectbox(
        "选择历史版本", list(reversed(ss.history)), label_visibility="collapsed"
    )
    st.download_button(
        "下载该版名册",
        ss.history[ver],
        ver.replace(":", "-") + ".xlsx",
        on_click="ignore",
    )
    st.caption("会话内最多保留最近 10 版。要恢复以前的版本，请下载并重新导入。")
    st.divider()
    if "vault_key" in ss:
        st.success(
            "正式名册 · "
            + ("本浏览器已加密保存" if ss.mode == "browser" else "云端已加密保存")
        )
        st.caption("请定期下载 Excel 备份。下载的文件未加密。")
    else:
        st.warning("尚未保存正式版，关闭前请确认或下载备份。")
    if st.button(
        "锁定并退出"
        if "vault_key" in ss or ss.mode != "browser"
        else "结束并清空本次会话"
    ):
        ss.clear()
        st.rerun()

st.title("组织架构管理")
if ss.get("example"):
    st.info("当前为虚构示例。请在「导入 Excel」中载入真实名册。")
if period:
    plan_info(t)
else:
    st.caption(
        f"{len(t.rows)} 个组织与岗位节点　·　{len(department_ids)} 张全景图　·　{len(ss.pages) + 2} 页分页明细　·　按名册状态统计，组织行不计入人数"
    )
    for col, label in zip(
        st.columns(5), [*ACTIVE, "空缺", "待入职", "待离职", "人选待定", "组织"]
    ):
        col.metric("仅组织" if label == "组织" else label, t.counts[label])
if "alert" in ss:
    st.success(ss.pop("alert"))
confirmation()
if "vault_key" in ss:
    st.caption("已解锁正式名册。每次确认变动后自动保存，离开时请锁定。")
edit, view, find, upload = st.tabs(["登记变动", "查看架构图", "查询名册", "导入 Excel"])


def label(k):
    r = t.by[k]
    return "  ·  ".join(
        x for x in [k, t.paths[k], r.role, r.city, r.name, r.territory] if x
    )


def cancel_form(text, uid):
    try:
        matches = cancellation_targets(t, text)
    except ValueError as err:
        st.warning(str(err))
        return
    if len(matches) > 1:
        st.info(f"匹配到 {len(matches)} 个岗位，请按部门和编号选择一个。")
    target = st.selectbox(
        "要取消的岗位",
        [r.id for r in matches],
        index=0 if len(matches) == 1 else None,
        format_func=lambda k: f"{label(k)}  ·  {t.by[k].state}",
        key=uid + "position",
        placeholder="搜索编号、部门、姓名或职务",
    )
    if not target:
        return
    old = t.by[target]
    reassign_to = ""
    if old.kind == "岗位" and t.kids[target]:
        st.info("此岗位有直接下属，请指定他们的新上级。下属及其团队将一起保留。")
        st.write("、".join(f"{r.label} {r.name}" for r in t.kids[target]))
        reassign_to = st.selectbox(
            "下属转至",
            destinations(t, old),
            index=None,
            format_func=label,
            key=uid + target + "move",
            placeholder="选择新的上级部门、组或管理岗位",
        )
        if not reassign_to:
            return
    try:
        updated, _ = change(
            t, CANCEL, old.name, target, text=text, reassign_to=reassign_to
        )
    except ValueError as err:
        st.warning(str(err))
        return
    st.write(t.paths[target])
    st.write(
        "　".join(x for x in (old.name, old.role, old.city, old.state, target) if x)
    )
    if old.kind == "岗位":
        effect = "将从当前名册和架构图移除这条岗位记录，不留空岗。"
    else:
        effect = f"将取消负责人岗位，保留「{old.label}」及其全部下属，不留负责人空岗。"
    count = t.counts[old.state]
    st.warning(
        f"{effect} {old.state}人数 {count} → {count - 1}。"
        if old.state != "空缺"
        else f"{effect} 空岗数 {count} → {count - 1}。在职人数不变。"
    )
    cleared = sum(
        bool(manager(r.note)) and not manager(updated.by[r.id].note)
        for r in t.rows
        if r.id != target and r.id in updated.by
    )
    if cleared:
        st.info(f"将清空 {cleared} 条失效的直属上级记录，请在调整后核对汇报关系。")
    if st.button(
        "确认取消岗位并保存" if "vault_key" in ss else "确认取消岗位并生成文件",
        type="primary",
        key=uid + target + reassign_to + "remove",
    ):
        try:
            save(
                updated,
                v,
                f"已取消岗位 {target}（{old.name} · {old.role or old.label}），未保留空岗。",
                target if target in updated.by else (reassign_to or old.parent),
            )
        except ValueError as err:
            st.error(str(err))


def handle():
    with st.form("entry" + v):
        text = st.text_input(
            "输入一条已生效的入职、离职或岗位取消消息",
            placeholder="例如「新增张三，部门人力资源部，岗位专员，地点上海」「李四离职了」或「王五岗位取消」",
            max_chars=150,
        )
        go = st.form_submit_button("识别变动", type="primary")
    if go:
        ss.pop("draft", None)
        try:
            ss.draft = (text, parse(text, t), uuid.uuid4().hex)
        except ValueError as err:
            st.warning(str(err))
    if "draft" not in ss:
        st.caption(
            "离职保留空岗。岗位取消不留空岗。可输入「取消空岗 N0004」，也可直接输入「岗位取消」再搜索。每次处理一个岗位，确认后生效。"
        )
        if t.log:
            st.markdown("#### 最近登记")
            st.dataframe(
                [
                    dict(
                        zip(
                            [
                                "时间",
                                "类型",
                                "编号",
                                "节点",
                                "原姓名",
                                "新姓名",
                                "原状态",
                                "新状态",
                            ],
                            a[:8],
                        )
                    )
                    for a in t.log[-8:][::-1]
                ],
                hide_index=True,
                width="stretch",
            )
        return
    text, (action, name, ident, hint, job, city), uid = ss.draft
    left, right = st.columns([6, 1])
    left.markdown("#### 核对变动")
    if right.button("放弃本次" if action == CANCEL else "取消", key=uid + "cancel"):
        ss.pop("draft", None)
        st.rerun()
    st.write("已识别", " · ".join(filter(None, [name, action])))
    st.caption("待确认的原句　" + text)
    if action == CANCEL:
        cancel_form(text, uid)
        return
    territory = None
    if action == "离职":
        opts = [
            r.id for r in t.rows if r.name == name and r.state in (*ACTIVE, "待离职")
        ]
        if ident:
            opts = [k for k in opts if k == ident]
        if not opts:
            st.warning("未找到对应的在职记录，请在查询名册中核对姓名或编号。")
            return
        if len(opts) > 1:
            st.warning(
                "此姓名对应多个岗位。本次只更新选中的一条，如有兼任，请逐一核对。"
            )
        target = st.selectbox(
            "离职岗位",
            opts,
            format_func=label,
            index=0 if len(opts) == 1 else None,
            key=uid + "off",
        )
        if not target:
            return
        old = t.by[target]
        st.info(
            f"{name} → TBH　　{old.state} → 空缺　　保留 {len(t.kids[target])} 个直接下级节点"
        )
        if old.note:
            st.caption("原备注将留在历史版本中。请核对仍适用的信息并填入下方备注。")
        role, place = "", ""
    else:
        known = [
            r.id for r in t.rows if r.name == name and r.state in (*ACTIVE, "待离职")
        ]
        if known:
            st.warning("已存在同名在职记录。请确认不是重复登记。")
            if not st.checkbox("已核实为同名人员或新增兼任", key=uid + "dup"):
                return
        opts = [
            r.id
            for r in t.rows
            if r.state == "空缺" or (r.state == "待入职" and r.name == name)
        ]
        if ident:
            opts = [k for k in opts if k == ident]

        def score(k):
            r = t.by[k]
            return (
                100 * (r.state == "待入职")
                + 10 * bool(hint and t.paths[k].startswith(t.paths[hint] + " > "))
                + 3 * bool(job and job == r.role)
                + bool(city and city == r.city)
            )

        opts.sort(key=score, reverse=True)
        pending = [k for k in opts if t.by[k].state == "待入职"]
        matches = [
            k
            for k in opts
            if hint and job and score(k) >= 13 and (not city or city == t.by[k].city)
        ]
        prefer_new = bool(
            hint
            and job
            and not ident
            and not pending
            and not matches
            and any(word in text for word in ("增加", "新增", "添加"))
        )
        add = (
            st.radio(
                "入职方式",
                ["填补空缺或确认待入职", "新增岗位"],
                horizontal=True,
                index=int(prefer_new),
                key=uid + "mode",
            )
            == "新增岗位"
        )
        if add:
            action = "新增"
            opts = [
                r.id
                for r in t.rows
                if (r.kind != "岗位" or t.kids[r.id]) and (not period or r != t.root)
            ]
            preferred = ident or hint
        else:
            candidates = pending or matches
            preferred = ident or (candidates[0] if len(candidates) == 1 else None)
            if not opts:
                st.warning("没有匹配的空缺。请核对编号，或选新增岗位。")
        target = st.selectbox(
            ("所属部门或组" if period else "直属上级")
            if add
            else "选择岗位，可搜索部门、职务或编号",
            opts,
            index=opts.index(preferred) if preferred in opts else None,
            format_func=label,
            key=uid + action,
            placeholder="输入关键词筛选",
        )
        if not target:
            return
        old = None if add else t.by[target]
        if old and old.note:
            st.caption("原备注　" + old.note)
        c1, c2 = st.columns(2)
        role = c1.text_input(
            "职务",
            job or (old.role if old else ""),
            key=uid + target + action + "role",
            max_chars=40,
        ).strip()
        place = c2.text_input(
            "工作地点",
            city or (old.city if old else ""),
            key=uid + target + action + "city",
            max_chars=40,
        ).strip()
        if expanded(t):
            match = re.search(r"角色(?:为|是)?[：:\s]*([^，,。\s]+)", text)
            territory = st.text_input(
                "角色（可选）",
                match[1] if match else old.territory if old else "",
                key=uid + target + action + "territory",
                max_chars=40,
            ).strip()
        if not role and (add or (old and old.kind == "岗位")):
            st.info("请补充职务后再确认。")
        st.info(
            f"{old.name if old else '新岗位'} → {name}　　{old.state if old else '新增'} → 在职　　{role}　{place}"
        )
    note = st.text_input(
        "更新后备注（可选）",
        value=old.note if old and old.kind != "岗位" else "",
        key=uid + target + action + "note",
    ).strip()
    a, _ = st.columns([1, 3])
    if a.button(
        "确认变动并保存" if "vault_key" in ss else "确认并生成文件",
        type="primary",
        key=uid + "save",
        disabled=(action != "离职" and not role and (not old or old.kind == "岗位")),
    ):
        try:
            updated, r = change(
                t, action, name, target, role, place, text, note, territory=territory
            )
            save(updated, v, f"{name} 的{action}已登记，岗位编号 {r.id}。", r.id)
        except ValueError as err:
            st.error(str(err))


with edit:
    handle()
with view:
    mode = st.radio(
        "查看方式",
        ["部门全景图", "分页明细"],
        horizontal=True,
        label_visibility="collapsed",
        key="chart_view",
    )
    if mode == "部门全景图":
        show_panorama(t, department_ids)
    else:
        allpages = ss.pages
        nums = [p["page"] for p in allpages]
        focus = ss.get("focus", 2)
        page = st.selectbox(
            "按部门定位",
            nums,
            index=nums.index(focus) if focus in nums else 0,
            format_func=lambda i: allpages[i - 2]["title"],
            key="chart" + v,
        )
        st.image(image_src(svg(ss.pages[page - 2])), width="stretch")
        st.caption(
            "浅绿色表示招聘岗，浅黄色表示兼任、多岗或人选待定。"
            if period
            else "浅绿色表示空缺，浅黄色表示待入职或待离职。括号数字沿用参考编制，金色框为本页上级。"
        )
with find:
    q = st.text_input("按姓名、角色、部门、地点或编号搜索").strip().lower()
    states = st.multiselect(
        "状态筛选", [*ACTIVE, "空缺", "待入职", "待离职", "人选待定", "组织"]
    )
    hits = [
        r
        for r in t.rows
        if (not states or r.state in states)
        and q
        in " ".join([r.name, r.territory, r.id, r.city, r.role, t.paths[r.id]]).lower()
    ]
    st.caption(f"找到 {len(hits)} 条记录")
    st.dataframe(
        [
            {
                "编号": r.id,
                "姓名": r.name,
                **({"角色": r.territory} if expanded(t) else {}),
                "职务": r.role,
                "状态": r.state,
                "地点": r.city,
                "组织路径": t.paths[r.id],
                "备注": r.note,
            }
            for r in hits
        ],
        width="stretch",
        hide_index=True,
    )
with upload:
    st.markdown("#### 用 Excel 批量更新")
    st.info(
        "如文件中含年度名册，优先使用最新年份。上传后核对人数和部门路径，确认后才替换当前版本。"
    )
    st.write(
        "年度表可直接修改部门名称和路径。整组更名或调整归属时，请更新该组所有相关行。新名称不受旧下拉列表限制。"
        if period
        else "只需编辑「人员名册」的九列。新增人员在表尾填写。按一级部门、二级部门、三级部门、组别依次选择，不适用的层级留空。调岗时请清空原来下级部门和组别的内容后重新选择。"
    )
    st.caption(
        "年度名册中，空缺与人选待定均占 HC。兼任不重复计编。请保留隐藏编号与工作表。"
        if period
        else "直属上级可单独填写。新增组别可在组别列输入以「组」结尾的名称。离职时保留原行，选「离职」移除人员，选「空缺」保留岗位。请保留隐藏的关联码和工作表。兼容六列、十列旧版名册和原路径版。"
    )
    up = st.file_uploader("上传 xlsx", type=["xlsx"], key="upload" + v)
    if up:
        try:
            other = read(up.getvalue())
            details(other)
            if year(other):
                plan_info(other)
                if expanded(other):
                    st.caption(
                        "部门出图顺序　"
                        + " → ".join(n.label for n in departments(other))
                    )
            diff = [
                k
                for k, r in other.by.items()
                if t.by.get(k) != r or t.paths.get(k) != other.paths[k]
            ]
            removed = set(t.by) - set(other.by)
            st.write(
                f"导入后共 {len(other.rows)} 个节点，其中新增或修改 {len(diff)} 个，移除 {len(removed)} 个。"
            )
            new_groups = [
                other.paths[k]
                for k in diff
                if k not in t.by and other.by[k].kind == "处/组"
            ]
            if new_groups and not year(other):
                st.warning("请核对将要新增的组别，尤其是调岗时保留的旧组名。")
                st.text("\n".join(new_groups))
            if diff or removed:
                st.dataframe(
                    [
                        {
                            "编号": k,
                            "原姓名": getattr(t.by.get(k), "name", ""),
                            "新姓名": getattr(other.by.get(k), "name", ""),
                            **(
                                {
                                    "原角色": getattr(t.by.get(k), "territory", ""),
                                    "新角色": getattr(other.by.get(k), "territory", ""),
                                }
                                if expanded(other) or expanded(t)
                                else {}
                            ),
                            "原路径": t.paths.get(k, ""),
                            "新路径": other.paths.get(k, ""),
                        }
                        for k in diff + sorted(removed)
                    ],
                    hide_index=True,
                    width="stretch",
                )
            if len(other.log) < len(t.log):
                st.warning("导入文件的操作日志比当前版本少，旧日志可在历史版本中查看。")
            if "vault_key" in ss:
                st.warning("确认导入会替换当前正式名册，包括变动记录。请先备份。")
            if st.button(
                "确认替换正式名册并保存" if "vault_key" in ss else "确认导入并生成文件",
                type="primary",
                key=hashlib.sha256(up.getvalue()).hexdigest(),
            ):
                save(other, v, "已导入新名册。")
        except ValueError as err:
            st.error(str(err))
        except Exception:
            st.error("无法读取此文件，请检查表格格式和数据。")
