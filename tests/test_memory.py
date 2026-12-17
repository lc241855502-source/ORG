import base64
import unittest
from unittest.mock import Mock, patch

from roster import TEMPLATE, change, parse, read, workbook
from vault import Conflict, Key, PrivateStore, StoreError, unlock


def response(data, status=200):
    return Mock(status_code=status, json=lambda: data)


class SavedRoster(unittest.TestCase):
    def test_resume_after_change(self):
        data = TEMPLATE.read_bytes()
        key = Key.derive("sample-passphrase")
        first = key.seal(data, "time1")
        self.assertNotEqual(first, key.seal(data, "time1"))
        recovered, stamp, contents = unlock(first, "sample-passphrase")
        self.assertEqual((stamp, contents), ("time1", data))
        updated, _ = change(read(contents), "离职", "示例乙", "N0003")
        second = recovered.seal(workbook(updated), "time2")
        _, stamp, contents = unlock(second, "sample-passphrase")
        self.assertEqual(stamp, "time2")
        self.assertEqual(read(contents).rows, updated.rows)
        self.assertEqual(read(contents).log, updated.log)
        with self.assertRaises(StoreError):
            unlock(first, "wrong")
        corrupt = bytearray(base64.b64decode(first))
        corrupt[-1] ^= 1
        with self.assertRaises(StoreError):
            unlock(base64.b64encode(corrupt), "sample-passphrase")

    def test_language(self):
        tree = read(TEMPLATE.read_bytes())
        self.assertEqual(
            parse("新增张三，部门人力资源部，岗位专员，地点上海", tree),
            ("入职", "张三", "", "N0002", "专员", "上海"),
        )
        self.assertEqual(parse("减少示例乙", tree)[:2], ("离职", "示例乙"))
        for message in [
            "减少甲乙和示例乙",
            "减少示例乙，示例丁",
            "明天增加张三",
            "暂不减少示例乙",
        ]:
            with self.assertRaises(ValueError):
                parse(message, tree)

    @patch("vault.requests.request")
    def test_private_sync(self, request):
        store = PrivateStore("owner/demo", "unused")
        private = response({"private": True, "visibility": "private"})
        blob = Key.derive("sample-passphrase").seal(TEMPLATE.read_bytes(), "t")
        previous = response(
            {"content": blob + "\n", "encoding": "base64", "sha": "first"}
        )
        request.side_effect = [
            private,
            response({}, 404),
            response({"content": {"sha": "first"}}, 201),
        ]
        self.assertEqual(store.save(blob, None), "first")
        self.assertEqual(request.call_args.kwargs["json"]["content"], blob)
        self.assertNotIn("sha", request.call_args.kwargs["json"])
        request.side_effect = [private, previous]
        self.assertEqual(store.load(), (blob, "first"))
        request.side_effect = [private, previous]
        self.assertEqual(store.save(blob, None), "first")
        request.side_effect = [private, previous]
        with self.assertRaises(Conflict):
            store.save("different", "outdated")
        request.side_effect = [
            private,
            previous,
            response({"content": {"sha": "second"}}),
        ]
        self.assertEqual(store.save("updated", "first"), "second")
        self.assertEqual(request.call_args.kwargs["json"]["sha"], "first")
        request.side_effect = [private, previous, response({}, 409)]
        with self.assertRaises(Conflict):
            store.save("third", "first")

    @patch("vault.requests.request")
    def test_no_public_write(self, request):
        request.return_value = response({"private": False, "visibility": "public"})
        with self.assertRaises(StoreError):
            PrivateStore("owner/public", "unused").save("blob", None)
        self.assertEqual(request.call_count, 1)
        self.assertEqual(request.call_args.args[0], "GET")
