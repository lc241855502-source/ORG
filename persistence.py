"""Streamlit state transitions for first confirmation, resume and durable edits."""

import hmac
import uuid
from collections.abc import Mapping
from pathlib import Path

import streamlit as st
from streamlit.errors import StreamlitSecretNotFoundError

from roster import read
from vault import Conflict, Key, PrivateStore, StoreError, unlock

_bridge = st.components.v2.component(
    "encrypted_roster",
    html="<span></span>",
    js=Path(__file__).with_name("browser_store.js").read_text(encoding="utf-8"),
)


def _settings():
    try:
        config = st.secrets.get("roster_store")
    except StreamlitSecretNotFoundError:
        return None
    if config is None:
        return None
    if (
        not isinstance(config, Mapping)
        or not all(
            isinstance(config.get(k), str) and config[k].strip()
            for k in ("repo", "token", "password")
        )
        or not 12 <= len(config["password"].strip()) <= 256
        or len(config["password"]) > 256
    ):
        st.error(
            "云端配置不完整。请检查 Streamlit Secrets 的 roster_store 设置，口令至少 12 位。"
        )
        st.stop()
    return config


def _bridge_io(job):
    result = _bridge(data=job, key="vault_" + job["id"], on_reply_change=lambda: None)
    reply = result.reply
    if not reply or reply.get("id") != job["id"]:
        st.caption(
            "正在加密保存，请稍候…"
            if job["op"] == "write"
            else "正在检查本浏览器的正式名册…"
        )
        if st.button("重新检查存储"):
            job["id"] = uuid.uuid4().hex
            st.rerun()
        st.stop()
    if reply["status"] == "conflict":
        raise Conflict(
            "其他标签页已更新名册，本次修改未写入。请刷新后解锁最新版本并重新核对。"
        )
    if reply["status"] != "ok":
        raise StoreError(
            "浏览器不允许保存数据或空间不足。请使用普通窗口并允许网站存储。"
        )
    return reply.get("payload")


def _open(blob, password, export, *, migrate=False):
    key, stamp, data = unlock(blob, password)
    ss = st.session_state
    try:
        tree = read(data)
        x, p, pages = export(tree)
        if read(x).rows != tree.rows:
            raise ValueError
    except Exception:
        raise StoreError("已解密，但无法恢复名册。请保留备份并检查文件版本。") from None
    ss.current = stamp
    ss.history = {stamp: x}
    ss.tree = tree
    ss.x, ss.p, ss.pages = x, p, pages
    ss.example = False
    if migrate:
        # This is a preview. Only confirmation() may create the first cloud
        # version, using the cloud key, never the old browser key.
        ss.pop("migration_probe", None)
        ss.pop("migration_blob", None)
        ss.alert = (
            "已读取原浏览器的名册，请核对后确认保存到云端。原浏览器的备份会保留。"
        )
        st.rerun()
    ss.vault_key = key
    ss.saved_blob = blob
    ss.alert = (
        "已读取云端正式名册。" if ss.mode != "browser" else "已载入上次确认的正式名册。"
    )
    st.rerun()


def _login(config, export):
    ss = st.session_state
    st.title("科林集团组织架构管理")
    if config:
        st.write("云端加密名册")
        st.caption(
            "在任一电脑输入管理口令，读取最新正式名册。支持四级部门和角色，确认变动后自动同步。"
        )
    else:
        st.write("此浏览器已有正式名册。输入保存时设置的口令，即可继续登记变动。")
    with st.form("unlock", clear_on_submit=True):
        secret = st.text_input("名册口令", type="password", max_chars=256)
        submit = st.form_submit_button("解锁并继续", type="primary")
    if submit:
        try:
            if config:
                if not hmac.compare_digest(
                    secret.encode(), config["password"].encode()
                ):
                    raise StoreError("管理口令不正确。")
                store = PrivateStore(config["repo"], config["token"])
                blob, sha = store.load()
                ss.remote_sha = sha
                if blob is None:
                    ss.cloud_ready = True
                    ss.saved_blob = None
                    st.rerun()
            else:
                blob = ss.saved_blob
            _open(blob, secret, export)
        except StoreError as exc:
            st.error(str(exc))
    if not config:
        st.caption(
            "口令无法找回。请保管好 Excel 备份，清除站点数据会移除本浏览器的正式名册。"
        )
    st.stop()


def _first_cloud_import(export):
    """Only reached after the cloud login found no remote snapshot."""
    ss = st.session_state
    st.title("首次启用云端加密保存")
    st.info(
        "云端还没有正式名册。请从原电脑读取，或导入最新的 Excel 备份。核对并确认前不会写入云端。"
    )
    if st.button("从本浏览器读取已保存的名册"):
        ss.migration_probe = {"id": uuid.uuid4().hex, "op": "read"}
        ss.pop("migration_blob", None)
    if st.button("改用 Excel 备份导入"):
        ss.pop("migration_blob", None)
        ss.pop("migration_probe", None)
        ss.import_excel = True
        st.rerun()
    if st.button("退出云端登录"):
        ss.clear()
        st.rerun()
    if "migration_probe" in ss:
        try:
            ss.migration_blob = _bridge_io(ss.migration_probe)
        except StoreError as exc:
            st.error(str(exc))
        del ss.migration_probe
    if ss.get("migration_blob"):
        with st.form("local_migration", clear_on_submit=True):
            old = st.text_input("原浏览器名册口令", type="password", max_chars=256)
            submit = st.form_submit_button("解锁并预览原名册", type="primary")
        if submit:
            try:
                _open(ss.migration_blob, old, export, migrate=True)
            except StoreError as exc:
                st.error(str(exc))
    elif "migration_blob" in ss:
        st.warning(
            "这个浏览器没有保存过正式名册。请在原电脑的原浏览器打开此网址，或选择 Excel 备份。"
        )
    st.stop()


def start(export):
    ss = st.session_state
    config = _settings()
    mode = "browser" if config is None else "cloud:" + config["repo"]
    if ss.get("mode") not in (None, mode):
        ss.clear()
    ss.mode = mode
    if "pending" in ss:
        _finish(config)
    if "tree" in ss:
        return
    if config:
        if not ss.get("cloud_ready"):
            _login(config, export)
        if not ss.get("import_excel"):
            _first_cloud_import(export)
        return
    if "saved_blob" not in ss:
        if "probe" not in ss:
            ss.probe = {"id": uuid.uuid4().hex, "op": "read"}
        try:
            ss.saved_blob = _bridge_io(ss.probe)
            del ss.probe
            st.rerun()
        except StoreError as exc:
            st.warning(str(exc))
            if st.button("重试读取"):
                del ss.probe
                st.rerun()
            if st.button("仅本次使用，不保存"):
                ss.temporary = True
                ss.saved_blob = None
                st.rerun()
            st.stop()
    if ss.saved_blob is not None:
        _login(None, export)


def _finish(config):
    ss = st.session_state
    pending = ss.pending
    job = pending["job"]
    try:
        if config:
            store = PrivateStore(config["repo"], config["token"])
            ss.remote_sha = store.save(job["next"], ss.remote_sha)
        else:
            _bridge_io(job)
    except StoreError as exc:
        st.error(str(exc))
        st.write("尚未确认保存成功。可先下载本次改动的 Excel，刷新后核对最新版本。")
        st.download_button(
            "下载本次改动备份", pending["x"], "名册-待核对.xlsx", on_click="ignore"
        )
        if not isinstance(exc, Conflict) and st.button("重试保存"):
            job["id"] = uuid.uuid4().hex
            st.rerun()
        if st.button("退出并重新读取"):
            ss.clear()
            st.rerun()
        st.stop()
    ss.saved_blob = job["next"]
    ss.vault_key = pending["key"]
    ss.pop("cloud_ready", None)
    ss.pop("import_excel", None)
    apply(pending["values"])
    del ss.pending
    st.rerun()


def apply(values):
    ss = st.session_state
    ss.update(values)
    ss.history[ss.current] = ss.x
    while len(ss.history) > 10:
        del ss.history[next(iter(ss.history))]
    ss.pop("draft", None)


def commit(values, key=None):
    ss = st.session_state
    key = key or ss.get("vault_key")
    if key is None:
        apply(values)
    else:
        blob = key.seal(values["x"], values["current"])
        job = {
            "id": uuid.uuid4().hex,
            "op": "write",
            "previous": ss.saved_blob,
            "next": blob,
        }
        ss.pending = {"job": job, "key": key, "x": values["x"], "values": values}
    st.rerun()


def confirmation():
    ss = st.session_state
    if ss.get("example") or ss.get("temporary") or "vault_key" in ss:
        return
    cloud = ss.mode != "browser"
    st.info(
        "当前为待确认的第一版。可以先查看架构图、核对名册或登记变动，确认后才会保存。"
    )
    with st.expander("确认并保存为正式名册", expanded=True):
        if cloud:
            st.caption(
                "将加密写入已配置的私有仓库。以后用管理口令解锁，确认变动后自动同步。"
            )
        else:
            st.caption(
                "加密保存在这台设备的当前浏览器。请使用普通窗口，保管口令和 Excel 备份。清除网站数据后需要重新导入。"
            )
        with st.form("approve_first", clear_on_submit=True):
            if not cloud:
                a, b = st.columns(2)
                password = a.text_input(
                    "设置名册口令（至少 12 位）", type="password", max_chars=256
                )
                repeat = b.text_input("再次输入口令", type="password", max_chars=256)
            submit = st.form_submit_button(
                "确认并加密保存到云端" if cloud else "确认并保存第一版", type="primary"
            )
        if submit:
            if cloud:
                password = _settings()["password"]
            elif len(password.strip()) < 12 or password != repeat:
                st.error("请设置至少 12 位的口令，并确保两次输入一致。")
                return
            values = {
                "x": ss.x,
                "current": ss.current,
                "alert": "云端第一版已加密保存。换电脑时打开同一网址，输入管理口令即可继续。"
                if cloud
                else "第一版已加密保存。以后解锁即可继续，确认的变动会自动保存。",
            }
            commit(values, Key.derive(password))
