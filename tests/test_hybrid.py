import base64
import http.client
import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from cryptography.hazmat.primitives.serialization import Encoding, PublicFormat

import app
import database
import hybrid
import update_feed
import web_assets
from scripts.package_web import package
from tests.test_database import sample_data

UI = Path(__file__).resolve().parents[1] / "ui"


class HybridTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.db = str(Path(tmp.name) / "test.db")
        database.save_database(self.db, sample_data(), backup=False)
        self.cache = Path(tmp.name) / "web.json"
        self.server = hybrid.LedgerService(app.Api(self.db), UI, self.cache, app.__version__)
        self.server.__enter__()
        self.addCleanup(self.server.__exit__)

    def rpc(self, token, name, args=(), origin=None, host=None):
        conn = http.client.HTTPConnection(*self.server.server_address, timeout=4)
        try:
            conn.request("POST", "/api", json.dumps([name, args]), {
                "Host": host or self.server.host, "Origin": origin or self.server.origin,
                "Authorization": "Bearer " + token, "Content-Type": "application/json"})
            response = conn.getresponse()
            return response.status, json.load(response)
        finally:
            conn.close()

    def connect(self, desktop=False):
        key = self.server.url(desktop).split("#")[1]
        return self.rpc(key, "connect")[1]["value"]["token"]

    def test_only_authorized_local_requests(self):
        t = self.connect()
        self.assertEqual(self.server.server_address[0], "127.0.0.1")
        self.assertEqual(self.rpc(t, "load_state", origin="https://example.org")[0], 403)
        self.assertEqual(self.rpc(t, "load_state", host="example.org")[0], 403)
        self.assertEqual(self.rpc("invalid", "load_state")[0], 403)
        self.assertEqual(self.rpc(t, "load_state")[0], 200)
        for name, args in [("load_state", [self.db]), ("open_path", [self.db]),
                           ("export_editable_workbook", ["bad.xlsx"]), ("install_update", []),
                           ("_load_state", []), ("pick_store", [])]:
            self.assertEqual(self.rpc(t, name, args)[0], 400)
        self.assertIsNone(self.server.assets.get("/../app.py"))
        self.rpc(t, "disconnect")
        self.assertEqual(self.rpc(t, "save_data")[0], 403)

    def test_stale_browser_cannot_overwrite_desktop(self):
        a, b = self.connect(True), self.connect()
        data = self.rpc(a, "load_state")[1]["value"]["data"]
        other = self.rpc(b, "load_state")[1]["value"]["data"]
        data["合同订单"][0]["客户"] = "新名称"
        self.assertEqual(self.rpc(a, "save_data", [data])[0], 200)
        status, result = self.rpc(b, "save_data", [other])
        self.assertEqual(status, 400)
        self.assertIn("修订", result["error"])
        self.assertEqual(database.load_database(self.db)["合同订单"][0]["客户"], "新名称")

    def test_signed_web_update_offline_and_tamper(self):
        key = Ed25519PrivateKey.generate()
        pub = key.public_key().public_bytes(Encoding.Raw, PublicFormat.Raw)
        with patch.object(update_feed, "RELEASE_PUBLIC_KEY", base64.b64encode(pub)):
            raw = package(UI, "1.16.1", key)
            with patch.object(update_feed, "open_url", return_value=io.BytesIO(raw)):
                self.assertEqual(self.server.assets.check(), "1.16.1")
            self.assertEqual(web_assets.Assets(UI, self.cache, app.__version__).version, "1.16.1")
            broken = raw.replace(b"1.16.1", b"1.16.2")
            with patch.object(update_feed, "open_url", return_value=io.BytesIO(broken)):
                with self.assertRaises(Exception):
                    self.server.assets.check()
            self.assertEqual(self.cache.read_bytes(), raw)
            self.cache.write_bytes(broken)
            self.assertEqual(web_assets.Assets(UI, self.cache, app.__version__).version, app.__version__)

    def test_preview_is_separate_and_seeded_once(self):
        from preview import seed
        dest = self.cache.parent / "demo" / "preview.db"
        seed(Path(self.db), dest)
        data = database.load_database(dest)
        data["合同订单"][0]["客户"] = "副本修改"
        database.save_database(dest, data, backup=False)
        seed(Path(self.db), dest)
        self.assertEqual(database.load_database(dest)["合同订单"][0]["客户"], "副本修改")
        self.assertNotEqual(database.load_database(self.db)["合同订单"][0]["客户"], "副本修改")
        self.server.preview = True
        desktop = self.connect(True)
        self.assertEqual(self.rpc(desktop, "load_state", [str(dest)])[0], 400)
        self.assertEqual(self.rpc(desktop, "pick_store")[0], 400)
