import hashlib
import io
import json
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import app
import updater


class UpdateFlowTests(unittest.TestCase):
    def test_download_does_not_install(self):
        api = app.Api("unused.db")
        data = b"x" * 300000
        asset = dict(version="99.0.0", size=len(data), url="signed", name="package.zip",
                     sha256=hashlib.sha256(data).hexdigest())
        with mock.patch.object(app.update_feed, "latest_asset", return_value=asset), \
                mock.patch.object(app.update_feed, "open_url", side_effect=[io.BytesIO(b"x"), io.BytesIO(data)]), \
                mock.patch.object(app.subprocess, "Popen") as launch:
            with self.assertRaises(ValueError):
                api.download_update(asset["version"])
            self.assertIsNone(api._ready_package)
            self.assertEqual(api.download_update(asset["version"]), len(data))
            self.assertEqual(api.update_progress()["received"], len(data))
            self.assertEqual(api.download_update(asset["version"]), len(data))
            launch.assert_not_called()
            api._ready_package[1].cleanup()

    def test_single_file_upgrade_and_rollback(self):
        for healthy in (True, False):
            with self.subTest(healthy=healthy), tempfile.TemporaryDirectory() as folder:
                root = Path(folder)
                stage = root / "stage"
                stage.mkdir()
                live = root / "renamed.exe"
                live.write_bytes(b"old")
                (stage / "BKTC_Ledger.exe").write_bytes(b"new")
                sibling = root / "unrelated.txt"
                sibling.write_text("keep")
                db = root / "live.db"
                con = sqlite3.connect(db)
                con.execute("create table test (n int)")
                con.close()
                state = dict(target_dir=str(root), stage_dir=str(stage), previous_dir="unused",
                             database_path=str(db), database_backup=str(root / "backup.db"),
                             result_path=str(root / "result"), health_marker=str(root / "marker"),
                             executable_relative=live.name, version="99.0.0", single_exe=True)
                def launch(args, cwd):
                    if healthy:
                        updater.mark_healthy(state["health_marker"], state["result_path"], "99.0.0", str(db))
                    return mock.Mock(**{"poll.return_value": 1})
                replace = updater.os.replace
                locked = [True]
                def transient(src, dst):
                    if Path(src) == live and locked:
                        locked.pop()
                        raise PermissionError("still running")
                    replace(src, dst)
                with mock.patch.object(updater.os, "replace", side_effect=transient):
                    result = updater.apply_update(state, wait_for_exit=lambda *_: None, launch=launch)
                self.assertEqual(result["ok"], healthy)
                self.assertEqual(live.read_bytes(), b"new" if healthy else b"old")
                self.assertEqual(sibling.read_text(), "keep")
                self.assertTrue(db.exists())
