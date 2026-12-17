"""Encrypt the standard workbook, and optionally sync it to a private GitHub repo."""

from __future__ import annotations

import base64
import binascii
import hashlib
import os
import re
from dataclasses import dataclass, field

import requests
from cryptography.exceptions import InvalidTag
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

MAGIC = b"Clinico-ORG-v1\0"
MAX_CLOUD = 950_000


class StoreError(Exception):
    pass


class Conflict(StoreError):
    pass


@dataclass(frozen=True)
class Key:
    salt: bytes
    secret: bytes = field(repr=False)

    @classmethod
    def derive(cls, password, salt=None):
        if salt is None:
            salt = os.urandom(16)
        secret = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 600_000, 32)
        return cls(salt, secret)

    def seal(self, workbook, stamp):
        nonce = os.urandom(12)
        header = MAGIC + self.salt + nonce
        data = stamp.encode("ascii") + b"\n" + workbook
        return base64.b64encode(
            header + AESGCM(self.secret).encrypt(nonce, data, header)
        ).decode("ascii")


def unlock(blob, password):
    try:
        raw = base64.b64decode(blob, validate=True)
        n = len(MAGIC)
        if not raw.startswith(MAGIC) or len(raw) < n + 44:
            raise ValueError
        key = Key.derive(password, raw[n : n + 16])
        header = raw[: n + 28]
        data = AESGCM(key.secret).decrypt(header[-12:], raw[n + 28 :], header)
        stamp, workbook = data.split(b"\n", 1)
        return key, stamp.decode("ascii"), workbook
    except (InvalidTag, ValueError, binascii.Error, TypeError):
        raise StoreError("口令不正确或保存的数据已损坏，原记录未修改。") from None


class PrivateStore:
    """GitHub Contents API. Only encrypted snapshots cross this boundary."""

    def __init__(self, repo, token):
        if (
            not re.fullmatch(r"[A-Za-z0-9-]+/[A-Za-z0-9_.-]+", repo)
            or repo.split("/")[1] in (".", "..")
            or not token
        ):
            raise StoreError("请检查私有仓库名称和访问令牌。")
        self.url = "https://api.github.com/repos/" + repo
        self.headers = {
            "Authorization": "Bearer " + token,
            "Accept": "application/vnd.github+json",
            "Cache-Control": "no-cache",
        }

    def _request(self, method, path="", **kwargs):
        try:
            result = requests.request(
                method,
                self.url + path,
                headers=self.headers,
                timeout=(5, 20),
                allow_redirects=False,
                **kwargs,
            )
            if result.status_code in (409, 422) and method == "PUT":
                raise Conflict(
                    "远端版本已变化或拒绝提交。请重新打开应用并核对最新名册。"
                )
            if (
                result.status_code == 404
                and method == "GET"
                and path.startswith("/contents/")
            ):
                return None
            if result.status_code not in (200, 201):
                raise StoreError(
                    f"私有仓库请求失败（{result.status_code}）。请检查访问权限和分支保护。"
                )
            data = result.json()
            if not isinstance(data, dict):
                raise ValueError
            return data
        except (requests.RequestException, ValueError):
            raise StoreError("暂时无法确认私有仓库状态，请稍后重试。") from None

    def _check(self):
        meta = self._request("GET")
        if meta.get("private") is not True or meta.get("visibility") != "private":
            raise StoreError("已阻止读写。名册只能连接私有仓库，请勿选择公开的 ORG。")

    def load(self):
        self._check()
        data = self._request(
            "GET", "/contents/roster/current.enc", params={"ref": "main"}
        )
        if data is None:
            return None, None
        try:
            blob = "".join(data["content"].split())
            if data["encoding"] != "base64" or not blob or not data["sha"]:
                raise ValueError
            return blob, data["sha"]
        except (KeyError, ValueError, AttributeError):
            raise StoreError(
                "无法读取加密名册，已停止写入。请检查文件大小和格式。"
            ) from None

    def save(self, blob, expected):
        if len(blob) * 3 // 4 > MAX_CLOUD:
            raise StoreError("加密文件超过同步容量，请下载备份并精简名册。")
        current, sha = self.load()
        if current == blob:
            return sha
        if sha != expected:
            raise Conflict(
                "另一台设备已保存新版本，已阻止覆盖。请重新打开应用并核对最新名册。"
            )
        payload = {
            "message": "Update encrypted roster",
            "branch": "main",
            "content": blob,
        }
        if expected is not None:
            payload["sha"] = expected
        result = self._request("PUT", "/contents/roster/current.enc", json=payload)
        written = (result.get("content") or {}).get("sha")
        if not written:
            raise StoreError("未收到保存回执，请重试。")
        return written
