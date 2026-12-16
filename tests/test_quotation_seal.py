import base64
from io import BytesIO
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import load_workbook
from PIL import Image

import app
import database
import quotation_seal


class SealTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.api = app.Api(str(self.root / "test.db"))
        self.api.load_state()
        self.q = self.api.save_quotation(dict(
            quote_no="DEMO", quote_date="2026-01-01", customer="测试客户",
            items=[dict(model="ABC", quantity=2, unit_price=100)]
        ))["quotation"]
        self.settings = dict(name="示例", department="营业部", date="2026-01-01")
        self.id = self.q["quote_id"]

    def preview(self, **options):
        return self.api.preview_quotation_seal(self.id, self.q["updated_at"],
                                                {**self.settings, **options})

    def test_export_uses_same_transparent_image_without_overwriting_original(self):
        with patch('app.os.path.expanduser', return_value=str(self.root)):
            original = Path(self.api.export_quotation(self.id)["path"])
            before = original.read_bytes()
            for pos in ("signature", "header"):
                view = self.preview(position=pos)
                output = Path(self.api.export_quotation(self.id, view["ticket"])["path"])
                self.assertIn("已盖章", output.name)
                with ZipFile(output) as z:
                    png = z.read("xl/media/image1.png")
                    self.assertEqual(png, base64.b64decode(view["png"]))
                    self.assertEqual(Image.open(BytesIO(png)).getpixel((0, 0))[3], 0)
                sheet = load_workbook(output).active
                self.assertEqual(sheet["H18"].value, "=E18*G18")
                anchor = sheet._images[0].anchor
                self.assertEqual(anchor._from.row, 3 if pos == "header" else sheet.max_row - 2)
                self.assertEqual(anchor.ext.cx, 540000)
                with self.assertRaises(ValueError):
                    self.api.export_quotation(self.id, view["ticket"])
            self.assertEqual(before, original.read_bytes())
            self.assertFalse(load_workbook(original).active._images)
            self.assertEqual(database.get_quotation(self.api.database_path, self.id), self.q)

    def test_stale_seal_and_edited_quote_are_rejected(self):
        old = self.preview()
        current = self.preview(shape="square", show_date=False, show_dept=False)
        with self.assertRaises(ValueError):
            self.api.export_quotation(self.id, old["ticket"])
        self.api.save_quotation(dict(self.q, customer="另一客户"))
        with self.assertRaises(ValueError):
            self.api.export_quotation(self.id, current["ticket"])

    def test_no_paths_or_unlocked_dates_from_assistant_profile(self):
        path = self.root / "config.json"
        path.write_text(json.dumps(dict(name="示例", font_path="private", year=2023, month=1, day=2)))
        with patch('seal_renderer.app_config_path', return_value=path):
            self.assertEqual(self.api.seal_profile(), {"name":"示例"})

    def test_invalid_inputs(self):
        for args in (dict(name="", show_date=False, show_dept=False),
                     dict(diameter_mm=3000), dict(date="2026-02-30"),
                     dict(position="A1"), dict(dpi=10000), dict(color=[0, 0, 300])):
            with self.assertRaises(ValueError):
                self.preview(**args)
