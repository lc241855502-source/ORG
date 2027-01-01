import unittest
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from annual import counts, demo_plan
from roster import BASE, read
from vault import Key, StoreError, unlock


class CloudImport(unittest.TestCase):
    def setUp(self):
        self.cfg = {
            "repo": "demo/private",
            "token": "fake",
            "password": "cloud-test-only",
        }
        self.old = "local-test-only"
        self.local = Key.derive(self.old).seal(
            demo_plan(), "2027-01-01 00:00:00.000000"
        )
        self.remote = None
        self.writes = 0
        for target, value in [
            ("persistence._settings", lambda: self.cfg),
            ("persistence._bridge_io", lambda job: self.local),
            ("streamlit.components.v2.component", None),
        ]:
            ctx = patch(target, value) if value else patch(target)
            ctx.start()
            self.addCleanup(ctx.stop)
        ctx = patch("persistence.PrivateStore")
        store = ctx.start().return_value
        self.addCleanup(ctx.stop)
        store.load.side_effect = lambda: (
            self.remote,
            "revision" if self.remote else None,
        )
        store.save.side_effect = self.write
        self.store = store

    def write(self, blob, expected):
        self.assertEqual(expected, "revision" if self.remote else None)
        self.remote = blob
        self.writes += 1
        return "revision"

    def session(self):
        app = AppTest.from_file(str(BASE / "app.py"), default_timeout=15)
        app.run()
        self.assertFalse(app.exception)
        return app

    def click(self, app, label):
        next(b for b in app.button if b.label == label).click().run()
        self.assertFalse(app.exception)

    def login(self):
        app = self.session()
        app.text_input[0].set_value(self.cfg["password"])
        self.click(app, "解锁并继续")
        return app

    def test_migration_rekeys_only_after_confirmation_and_other_device_can_unlock(self):
        app = self.login()
        self.click(app, "从本浏览器读取已保存的名册")
        app.text_input[0].set_value("wrong")
        self.click(app, "解锁并预览原名册")
        self.assertTrue(app.error)
        app.text_input[0].set_value(self.old)
        self.click(app, "解锁并预览原名册")
        self.assertEqual(self.writes, 0)
        self.assertNotIn("vault_key", app.session_state)
        self.click(app, "确认并加密保存到云端")
        self.assertEqual(self.writes, 1)
        self.assertNotEqual(self.remote, self.local)
        with self.assertRaises(StoreError):
            unlock(self.remote, self.old)
        cloud = unlock(self.remote, self.cfg["password"])[2]
        self.assertEqual(read(cloud).rows, read(unlock(self.local, self.old)[2]).rows)
        self.local = None
        other = self.login()
        self.assertEqual(counts(other.session_state["tree"].rows)["HC"], 4)
        self.assertEqual(
            other.session_state["tree"].rows, app.session_state["tree"].rows
        )
        self.assertEqual(self.writes, 1)

    def test_never_contact_storage_before_login(self):
        app = self.session()
        app.text_input[0].set_value("incorrect")
        self.click(app, "解锁并继续")
        self.assertTrue(app.error)
        self.store.load.assert_not_called()
        self.store.save.assert_not_called()

    def test_empty_browser_does_not_write(self):
        self.local = None
        app = self.login()
        self.click(app, "从本浏览器读取已保存的名册")
        self.assertTrue(app.warning)
        self.click(app, "改用 Excel 备份导入")
        self.click(app, "返回云端迁移选项")
        self.click(app, "退出云端登录")
        self.assertEqual(app.text_input[0].label, "名册口令")
        self.assertEqual(self.writes, 0)
