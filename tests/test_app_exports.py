"""Streamlit can hot-update app.py while retaining the previous chart module."""

from io import BytesIO
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree as E
from streamlit.testing.v1 import AppTest

from panorama import departments
from roster import BASE


class AppExports(TestCase):
    def test_cached_chart_and_deferred_downloads(self):
        def legacy_ppt(tree, pages=None):
            # This is the exact pre-panorama signature, without a covers option.
            return b"paginated"

        downloads = {}

        def capture(label, data, *args, **kwargs):
            downloads[label] = data
            return False

        with (
            patch("persistence._settings", return_value=None),
            # AppTest has no JavaScript runtime for the SVG viewer.
            patch("streamlit.components.v2.component"),
            patch("chart.ppt", legacy_ppt),
            patch("streamlit.download_button", side_effect=capture),
            patch(
                "streamlit.delta_generator.DeltaGenerator.download_button",
                side_effect=capture,
            ),
        ):
            app = AppTest.from_file(str(BASE / "app.py"), default_timeout=10)
            app.session_state["saved_blob"] = None
            app.run()
            self.assertFalse(app.exception)
            next(b for b in app.button if b.label == "试用虚构示例").click().run()
            self.assertFalse(app.exception)
            count = len(departments(app.session_state["tree"]))
        self.assertEqual(downloads["下载分页明细 PPT"], b"paginated")
        for label, expected in [
            ("下载当前全景 PPT", 1),
            ("下载全部部门全景 PPT", count),
        ]:
            generate = downloads[label]
            self.assertTrue(callable(generate))
            # Run after the Streamlit script has ended, without session state.
            with ZipFile(BytesIO(generate())) as deck:
                doc = E.fromstring(deck.read("ppt/presentation.xml"))
                self.assertEqual(len(doc.find("{*}sldIdLst")), expected)
