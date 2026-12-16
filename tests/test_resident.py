import tempfile
import unittest
from pathlib import Path

import app
import database
import local_web
import windows_host
from tests.test_database import sample_data


class ResidentTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.legacy = self.root / "legacy.json"

    def server(self):
        api = windows_host.select_database(self.root, self.legacy)
        return local_web.LedgerService(api, Path(__file__).resolve().parents[1] / "ui",
                                       self.root / "cache.json", app.__version__, resident=self.root)

    def test_one_use_pairing_remember_and_revoke(self):
        with self.server() as first:
            with self.assertRaises(ValueError):
                first.connect("")
            invite = first.pair_url().split("#")[1]
            device = first.connect(invite)["device"]
            self.assertNotIn(device, (self.root / "browsers.json").read_text())
            with self.assertRaises(ValueError):
                first.connect(invite)
        with self.server() as second:
            self.assertTrue(second.connect(device)["resident"])
            second.revoke()
            self.assertFalse(second.pages)
            with self.assertRaises(ValueError):
                second.connect(device)

    def test_legacy_selection_and_missing_path_fail_closed(self):
        original = self.root / "old.db"
        app._save_config(str(original), str(self.legacy), "old")
        with self.assertRaises(FileNotFoundError):
            windows_host.select_database(self.root, self.legacy)
        database.save_database(str(original), sample_data(), backup=False)
        api = windows_host.select_database(self.root, self.legacy)
        state = api.load_state()
        self.assertEqual(state["database_path"], str(original))
        self.assertEqual(state["operator_name"], "old")
        self.assertFalse((self.root / "data/BKTC_Ledger.db").exists())
