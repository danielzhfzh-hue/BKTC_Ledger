import contextlib
import csv
import io
import json
import hashlib
import shutil
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from types import SimpleNamespace
import zipfile

import app
import core
from create_portable_starter import create_starter_files


class ApiMigrationTests(unittest.TestCase):
    def test_order_csv_preserves_visible_order_currencies_and_literal_cells(self):
        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(Path, "home", return_value=Path(tmp)):
            api = app.Api(str(Path(tmp) / "ledger.db"))
            result = api.export_order_csv([
                {"job": "26BS002", "customer": " =1+1", "content": "型号, 说明\n第二行",
                 "currency": "USD", "total_untaxed": -10.5},
                {"job": "26BS001", "customer": "康肯", "currency": "RMB", "total_untaxed": 250},
            ])
            path = Path(result["path"])
            self.assertEqual(path.parent, Path(tmp) / "Downloads")
            self.assertTrue(path.read_bytes().startswith(b"\xef\xbb\xbf"))
            with path.open(encoding="utf-8-sig", newline="") as exported:
                rows = list(csv.DictReader(exported))
            self.assertEqual(result["rows"], 2)
            self.assertEqual([row["JOB"] for row in rows], ["26BS002", "26BS001"])
            self.assertEqual([row["币种"] for row in rows], ["USD", "RMB"])
            self.assertEqual(rows[0]["客户"], "' =1+1")
            self.assertEqual(rows[0]["订单内容"], "型号, 说明\n第二行")
            self.assertEqual(rows[0]["未税金额"], "-10.5")

    def test_failed_database_switch_restores_previous_backend_paths_and_revision(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "original.db"))
            api.load_state()
            previous = (api.database_path, api.xlsx_path, api.database_revision, api.legacy_json_path)
            preview = ("pending-token", object())
            api._editable_import = preview
            damaged = root / "damaged.db"
            damaged.write_bytes(b"not a sqlite database")
            with self.assertRaises(app.database.sqlite3.DatabaseError):
                api.load_state(str(damaged))
            self.assertEqual((api.database_path, api.xlsx_path, api.database_revision, api.legacy_json_path), previous)
            self.assertIs(api._editable_import, preview)
            self.assertEqual(api.load_state()["store_path"], str(root / "original.db"))

    def test_editable_export_returns_revision_of_exported_snapshot_not_later_database(self):
        with tempfile.TemporaryDirectory() as tmp:
            api = app.Api(str(Path(tmp) / "ledger.db"))
            exported = {"ok": True, "path": "editable.xlsx", "revision": 7, "rows": 12}
            with mock.patch.object(app.database, "export_editable_workbook", return_value=exported), \
                    mock.patch.object(app.database, "get_revision", return_value=8) as later_revision:
                result = api.export_editable_workbook("editable.xlsx")
                self.assertEqual(result["revision"], 7)
                later_revision.assert_not_called()

    def test_import_failure_preserves_preview_for_retry_but_new_preview_invalidates_old_token(self):
        with tempfile.TemporaryDirectory() as tmp:
            api = app.Api(str(Path(tmp) / "ledger.db"))
            prepared = SimpleNamespace(workbook_path="edited.xlsx", base_revision=1,
                                       current_revision=1, stale=False, changes=[],
                                       action_counts={}, table_counts={}, issues=[])
            saved = {"revision": 2, "data": core.empty_data(), "backup": "backup.db",
                     "issues": [], "audit_event_id": "event"}
            with mock.patch.object(app.database, "prepare_editable_import", return_value=prepared), \
                    mock.patch.object(app.database, "apply_editable_import",
                                      side_effect=[PermissionError("数据库不可写"), saved]) as apply:
                first = api.preview_editable_import("edited.xlsx")
                for confirmation in (1, "true", {}, None):
                    with self.assertRaises(ValueError):
                        api.confirm_editable_import(first["token"], confirmation)
                apply.assert_not_called()
                with self.assertRaises(PermissionError):
                    api.confirm_editable_import(first["token"], True)
                self.assertEqual(api._editable_import[0], first["token"])
                second = api.preview_editable_import("edited.xlsx")
                with self.assertRaises(ValueError):
                    api.confirm_editable_import(first["token"], True)
                result = api.confirm_editable_import(second["token"], True)
                self.assertEqual(result["revision"], 2)
                self.assertIsNone(api._editable_import)
                self.assertEqual(apply.call_count, 2)

    def test_editable_import_requires_matching_preview_and_second_confirmation(self):
        with tempfile.TemporaryDirectory() as tmp:
            api = app.Api(str(Path(tmp) / "ledger.db"))
            prepared = SimpleNamespace(workbook_path="edited.xlsx", base_revision=1,
                                       current_revision=1, stale=False, changes=[],
                                       action_counts={}, table_counts={}, issues=[])
            saved = {"revision": 2, "data": core.empty_data(), "backup": "backup.db",
                     "issues": [], "audit_event_id": "event"}
            with mock.patch.object(app.database, "prepare_editable_import", return_value=prepared), \
                    mock.patch.object(app.database, "apply_editable_import", return_value=saved) as apply:
                preview = api.preview_editable_import("edited.xlsx")
                with self.assertRaises(ValueError):
                    api.confirm_editable_import(preview["token"])
                with self.assertRaises(ValueError):
                    api.confirm_editable_import("wrong", True)
                apply.assert_not_called()
                result = api.confirm_editable_import(preview["token"], True)
                self.assertEqual(result["revision"], 2)
                self.assertEqual(api.database_revision, 2)
                with self.assertRaises(ValueError):
                    api.confirm_editable_import(preview["token"], True)
                self.assertEqual(apply.call_count, 1)

    def test_schema_for_js_keeps_options_and_derived_flag_in_fixed_positions(self):
        schema = app.schema_for_js()
        contract_fields = {field[0]: field for field in schema["合同订单"]}
        term_fields = {field[0]: field for field in schema["付款条件"]}

        self.assertEqual(contract_fields["设备型号"][2], [])
        self.assertTrue(contract_fields["设备型号"][3])
        self.assertFalse(contract_fields["JOB No"][3])
        self.assertIn("预付款", term_fields["款类"][2])
        self.assertFalse(term_fields["款类"][3])

    def test_default_legacy_source_is_not_reused_after_switching_database(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            legacy = root / "legacy.records.json"
            payload = {"tables": core.TABLES, "version": 1, "预警规则": {}}
            payload.update(core.empty_data())
            legacy.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
            api = app.Api(str(root / "default.db"), legacy_json_path=str(legacy))
            self.assertEqual(api.legacy_json_path, str(legacy))

            api._set_data_path(str(root / "another.db"))

            self.assertIsNone(api.legacy_json_path)
            state = api.load_state()
            self.assertEqual(state["database_path"], str(root / "another.db"))
            self.assertFalse(state["migration"])

    def test_portable_default_finds_data_next_to_executable_or_parent(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            app_dir = root / "BKTC_Ledger"
            app_dir.mkdir()
            executable = app_dir / "BKTC_Ledger.exe"
            parent_db = root / "BKTC_Ledger.db"
            parent_db.write_bytes(b"db")
            self.assertEqual(
                app._portable_default("BKTC_Ledger.db", str(executable)),
                str(parent_db),
            )
            local_db = app_dir / "BKTC_Ledger.db"
            local_db.write_bytes(b"db")
            self.assertEqual(
                app._portable_default("BKTC_Ledger.db", str(executable)),
                str(local_db),
            )

    def test_portable_default_prefers_sibling_data_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            executable = root / "releases" / "macOS" / "BKTC_Ledger.app" / "Contents" / "MacOS" / "BKTC_Ledger"
            data_dir = root / "releases" / "macOS" / "data"
            data_dir.mkdir(parents=True)
            data_file = data_dir / "BKTC_Ledger.db"
            data_file.write_bytes(b"db")
            self.assertEqual(
                app._portable_default("BKTC_Ledger.db", str(executable)),
                str(data_file),
            )

    def test_installation_dir_is_next_to_windows_exe_or_macos_app(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            windows_exe = root / "BKTC_Ledger" / "BKTC_Ledger.exe"
            mac_exe = root / "BKTC_Ledger.app" / "Contents" / "MacOS" / "BKTC_Ledger"

            self.assertEqual(
                app._application_install_dir(
                    str(windows_exe), platform_name="win32", frozen=True
                ),
                str(windows_exe.parent),
            )
            self.assertEqual(
                app._application_install_dir(
                    str(mac_exe), platform_name="darwin", frozen=True
                ),
                str(root),
            )

    def test_ephemeral_path_is_rejected(self):
        self.assertTrue(app._is_ephemeral_path("/private/tmp/bktc-ledger-audit/ledger.db"))
        self.assertFalse(app._is_ephemeral_path("/Users/danielzhu/projects/订单整理/BKTC_Ledger/data/BKTC_Ledger.db"))

    def test_mac_release_copy_is_redirected_to_canonical_project_data(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            release_path = str(root / "releases" / "macOS" / "data" / "BKTC_Ledger.db")
            expected = root / "data" / "BKTC_Ledger.db"
            expected.parent.mkdir()
            expected.write_bytes(b"db")

            self.assertEqual(
                app._prefer_canonical_mac_data(
                    release_path, "BKTC_Ledger.db", "darwin", str(root)
                ),
                str(expected),
            )
            self.assertEqual(
                app._prefer_canonical_mac_data(
                    release_path, "BKTC_Ledger.db", "win32", str(root)
                ),
                release_path,
            )

    def test_source_mode_uses_project_data_directory(self):
        legacy = "/Users/example/production.db"

        path = app._source_default("BKTC_Ledger.db", legacy, platform="win32")

        self.assertEqual(path, str(Path(app.APP_DIR) / "data" / "BKTC_Ledger.db"))

    def test_portable_starter_contains_openable_database_and_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            cp1252_stdout = io.TextIOWrapper(io.BytesIO(), encoding="cp1252")
            with contextlib.redirect_stdout(cp1252_stdout):
                database_path, workbook_path = create_starter_files(
                    Path(tmp) / "中文目录"
                )

            self.assertTrue(Path(database_path).is_file())
            self.assertTrue(Path(workbook_path).is_file())
            self.assertEqual(app.database.get_revision(database_path), 1)
            self.assertEqual(app.database.load_database(database_path), core.empty_data())

    def test_selected_database_is_persisted_and_workbook_path_is_derived(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            config_path = root / "config.json"
            database_path = root / "chosen.db"
            api = app.Api(
                str(root / "initial.db"),
                config_path=str(config_path),
            )

            state = api.load_state(store=str(database_path))

            self.assertEqual(state["database_path"], str(database_path))
            self.assertEqual(state["xlsx_path"], str(root / "chosen.xlsx"))
            self.assertFalse(state["xlsx_exists"])
            self.assertEqual(
                app._load_config(str(config_path)),
                {
                    "database_path": str(database_path),
                    "operator_name": api.operator_name,
                },
            )
            self.assertNotIn(
                "xlsx_path",
                json.loads(config_path.read_text(encoding="utf-8")),
            )

    def test_legacy_config_xlsx_path_is_ignored(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            config_path = root / "config.json"
            config_path.write_text(json.dumps({
                "database_path": str(root / "ledger.db"),
                "xlsx_path": str(root / "elsewhere" / "old.xlsx"),
            }), encoding="utf-8")

            config = app._load_config(str(config_path))

            self.assertEqual(config, {"database_path": str(root / "ledger.db")})

    def test_excel_roundtrip_is_not_exposed_by_desktop_api(self):
        with tempfile.TemporaryDirectory() as tmp:
            api = app.Api(str(Path(tmp) / "ledger.db"))

            self.assertFalse(hasattr(api, "export_editable"))
            self.assertFalse(hasattr(api, "preview_import"))
            self.assertFalse(hasattr(api, "apply_import"))

    def test_ui_exposes_quotation_workspace_without_excel_roundtrip_controls(self):
        html = (Path(app.APP_DIR) / "ui" / "index.html").read_text(encoding="utf-8")
        javascript = (Path(app.APP_DIR) / "ui" / "app.js").read_text(encoding="utf-8")

        self.assertIn('data-tab="报价单"', html)
        self.assertIn('id="btnQuoteNew"', html)
        self.assertIn('id="quoteHistoryModal"', html)
        self.assertIn('id="btnMoveInRequest"', html)
        self.assertIn('id="moveInModal"', html)
        self.assertIn('"quotation_history"', javascript)
        self.assertIn('get_move_in_request_defaults', javascript)
        self.assertIn('export_move_in_request', javascript)
        self.assertIn('tr.classList.toggle("selected", e.target.checked);\n    updateMoveInButton();', javascript)
        self.assertIn('call("quotation_defaults"', javascript)
        self.assertNotIn('id="btnExportEditable"', html)
        self.assertNotIn('id="btnImport"', html)

    def test_unwritable_packaged_windows_database_moves_without_xlsx_config(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            executable = root / "app" / "BKTC_Ledger.exe"
            packaged_db = executable.parent / "data" / "BKTC_Ledger.db"
            packaged_db.parent.mkdir(parents=True)
            packaged_db.write_bytes(b"database")
            user_data = root / "user-data"

            with mock.patch.object(app, "_path_is_writable", return_value=False):
                resolved = app._resolve_windows_database_path(
                    str(packaged_db), executable=str(executable),
                    platform_name="win32", frozen=True,
                    user_data_dir=str(user_data),
                )

            self.assertEqual(resolved, str(user_data / "BKTC_Ledger.db"))
            self.assertEqual(Path(resolved).read_bytes(), b"database")
            self.assertEqual(
                app._xlsx_path_for_database(resolved),
                str(user_data / "BKTC_Ledger.xlsx"),
            )

    def test_check_update_exposes_verified_vps_asset(self):
        asset = {"version": "9.8.7", "name": "BKTC_Ledger-macOS-arm64.tar.gz",
                 "url": "https://107.172.82.216/ledger/versions/9.8.7/BKTC_Ledger-macOS-arm64.tar.gz"}
        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(app.update_feed, "latest_asset", return_value=asset):
            result = app.Api(str(Path(tmp) / "ledger.db")).check_update()
        self.assertTrue(result["has_update"])
        self.assertEqual(result["asset_url"], asset["url"])

    def test_install_update_carries_live_windows_database_not_release_starter(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "BKTC_Ledger"
            data_dir = target / "data"
            data_dir.mkdir(parents=True)
            executable = target / "BKTC_Ledger.exe"
            executable.write_bytes(b"old app")
            database_path = data_dir / "BKTC_Ledger.db"
            connection = sqlite3.connect(database_path)
            connection.execute("CREATE TABLE values_table (value TEXT)")
            connection.execute("INSERT INTO values_table VALUES ('live-business-data')")
            connection.commit()
            connection.close()
            xlsx_path = data_dir / "BKTC_Ledger.xlsx"
            xlsx_path.write_bytes(b"live workbook")

            archive = io.BytesIO()
            with zipfile.ZipFile(archive, "w") as package:
                package.writestr("BKTC_Ledger/BKTC_Ledger.exe", b"new app")
            package_bytes = archive.getvalue()
            digest = hashlib.sha256(package_bytes).hexdigest()
            api = app.Api(str(database_path), config_path=str(root / "config.json"))
            api.xlsx_path = str(xlsx_path)

            def download(url, path, limit):
                if path.endswith(".sha256"):
                    Path(path).write_text(digest + "  package.zip\n", encoding="ascii")
                else:
                    Path(path).write_bytes(package_bytes)

            with mock.patch.object(app, "IS_FROZEN", True), \
                    mock.patch.object(api, "_install_locations", return_value=(
                        str(target), "BKTC_Ledger.exe", "Windows"
                    )), \
                    mock.patch.object(app.update_feed, "latest_asset", return_value={
                        "version": "9.8.7", "name": "BKTC_Ledger-Windows-x86_64.zip",
                        "url": "https://107.172.82.216/ledger/versions/9.8.7/BKTC_Ledger-Windows-x86_64.zip",
                        "size": len(package_bytes), "sha256": digest}), \
                    mock.patch.object(api, "_download_update_file", side_effect=download), \
                    mock.patch.object(app.subprocess, "Popen") as launch, \
                    mock.patch.object(app.threading, "Timer"):
                api.install_update(
                    "https://107.172.82.216/ledger/versions/9.8.7/BKTC_Ledger-Windows-x86_64.zip",
                    "",
                    "BKTC_Ledger-Windows-x86_64.zip", "9.8.7",
                )

            command = launch.call_args.args[0]
            state_path = Path(command[2])
            state = json.loads(state_path.read_text(encoding="utf-8"))
            staged_db = Path(state["stage_dir"]) / "data" / "BKTC_Ledger.db"
            connection = sqlite3.connect(staged_db)
            self.assertEqual(
                connection.execute("SELECT value FROM values_table").fetchone()[0],
                "live-business-data",
            )
            connection.close()
            self.assertEqual(
                (Path(state["stage_dir"]) / "data" / "BKTC_Ledger.xlsx").read_bytes(),
                b"live workbook",
            )
            self.assertTrue(Path(state["database_backup"]).is_file())
            shutil.rmtree(state["temporary_dir"], ignore_errors=True)
            shutil.rmtree(state["stage_parent"], ignore_errors=True)
            shutil.rmtree(state_path.parent, ignore_errors=True)

    def test_operator_name_is_persisted_and_used_for_audit(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            config_path = root / "config.json"
            api = app.Api(
                str(root / "ledger.db"),
                config_path=str(config_path), operator_name="初始操作人",
            )
            state = api.load_state()
            api.set_operator_name("张三")
            data = state["data"]
            data["合同订单"] = [{
                "记录ID": "contract-1", "JOB No": "26BS001", "客户": "客户A"
            }]

            result = api.save_data(data, state["rules"], {
                "source": "manual_save", "actions": ["new_order"]
            })
            audit = api.get_audit_events({}, 20)

            self.assertGreater(result["audit_change_count"], 0)
            self.assertEqual(audit["events"][0]["operator_name"], "张三")
            self.assertIn("new_order", audit["events"][0]["actions"])
            self.assertEqual(app._load_config(str(config_path))["operator_name"], "张三")

    def test_second_app_instance_cannot_overwrite_a_newer_revision(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = root / "shared.db"
            first = app.Api(str(db))
            second = app.Api(str(db))
            first_state = first.load_state()
            second_state = second.load_state()

            first.save_data(first_state["data"], first_state["rules"])

            with self.assertRaises(app.database.StaleImportError):
                second.save_data(second_state["data"], second_state["rules"])

    def test_unpaid_rows_api_returns_json_safe_public_fields(self):
        data = core.empty_data()
        data["合同订单"] = [{"JOB No": "26BS001", "客户": "测试客户"}]
        data["付款条件"] = [{"JOB No": "26BS001", "款类": "预付款", "比例%": 100}]
        data["设备台账"] = [{
            "JOB No": "26BS001", "製造番号": "26BS001-001", "機番": "A1",
            "未税单价": 100, "是否无偿": "否", "发货批次": "1",
        }]
        data["发货批次"] = [{"JOB No": "26BS001", "发货批次": "1"}]

        rows = app.Api("/tmp/bktc-query-test.db").get_unpaid_rows(data)

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["客户"], "测试客户")
        self.assertEqual(rows[0]["JOB No"], "26BS001")
        self.assertEqual(rows[0]["未回收金额"], 113)
        self.assertNotIn("inv_dt", rows[0])
        json.dumps(rows, ensure_ascii=False)

    def test_quotation_defaults_reuse_order_customer_model_and_terms(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "ledger.db"), operator_name="报价员")
            state = api.load_state()
            data = state["data"]
            data["合同订单"] = [{
                "记录ID": "contract-1", "JOB No": "26BS001", "客户": "客户A",
                "担当者": "张三", "币种": "RMB", "送货地点": "上海",
            }]
            data["付款条件"] = [{
                "记录ID": "term-1", "JOB No": "26BS001", "款类": "预付款",
                "比例%": 100, "账期天数": 0, "说明": "全额预付",
            }]
            data["发货批次"] = [{
                "记录ID": "ship-1", "JOB No": "26BS001", "发货批次": "1",
            }]
            data["设备台账"] = [
                {"记录ID": "dev-1", "JOB No": "26BS001", "设备型号": "KT1000",
                 "未税单价": 100, "是否无偿": "否", "发货批次": "1"},
                {"记录ID": "dev-2", "JOB No": "26BS001", "设备型号": "KT1000",
                 "未税单价": 100, "是否无偿": "否", "发货批次": "1"},
            ]
            api.save_data(data, state["rules"])

            defaults = api.quotation_defaults("26BS001")
            saved = api.save_quotation({
                "quote_no": "BJ-001", "quote_date": "2026-09-03",
                "customer": defaults["customer"], "source_job_no": "26BS001",
                "currency": defaults["currency"], "tax_rate": 13,
                "items": defaults["items"],
            })
            history = api.quotation_history("客户A", "KT1000")

            self.assertEqual(defaults["salesperson"], "张三")
            self.assertEqual(defaults["payment_terms"], "全额预付")
            self.assertEqual(defaults["items"], [{
                "model": "KT1000", "description": "", "quantity": 2,
                "unit": "台", "unit_price": 100,
            }])
            self.assertEqual(saved["quotation"]["customer"], "客户A")
            self.assertEqual(history[0]["quote_no"], "BJ-001")
            self.assertEqual(api.database_revision, saved["revision"])

    def test_saved_quotation_exports_to_downloads_without_changing_database(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "ledger.db"), operator_name="报价员")
            api.load_state()
            saved = api.save_quotation({
                "quote_no": "BJ/2026:001", "quote_date": "2026-09-03",
                "customer": "客户A", "currency": "RMB", "tax_rate": 13,
                "payment_terms": "签约后 30 日内付款",
                "items": [{
                    "model": "KT1000EPS-C300", "quantity": 2,
                    "unit": "台", "unit_price": 1000000,
                }],
            })
            revision = api.database_revision

            with mock.patch.object(app.os.path, "expanduser", return_value=str(root)):
                result = api.export_quotation(saved["quotation"]["quote_id"])

            exported = Path(result["path"])
            self.assertTrue(exported.is_file())
            self.assertEqual(exported.parent, root / "Downloads" / "报价单")
            self.assertNotIn("/", exported.name)
            self.assertNotIn(":", exported.name)
            self.assertEqual(api.database_revision, revision)
            self.assertEqual(result["quote_no"], "BJ/2026:001")

    def test_quotation_export_uses_timestamped_fallback_when_target_is_open(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "ledger.db"))
            api.load_state()
            saved = api.save_quotation({
                "quote_no": "BJ-OPEN", "quote_date": "2026-09-04",
                "customer": "客户A", "items": [{
                    "model": "KT1000", "quantity": 1, "unit_price": 100,
                }],
            })
            real_export = app.quotation_export.export_quotation_xlsx
            calls = []

            def export_with_open_file_fallback(quotation, path):
                calls.append(Path(path))
                if len(calls) == 1:
                    raise PermissionError(13, "file is open", path)
                return real_export(quotation, path)

            with mock.patch.object(app.os.path, "expanduser", return_value=str(root)), \
                    mock.patch.object(
                        app.quotation_export, "export_quotation_xlsx",
                        side_effect=export_with_open_file_fallback,
                    ):
                result = api.export_quotation(saved["quotation"]["quote_id"])

            self.assertEqual(len(calls), 2)
            self.assertNotEqual(calls[0], calls[1])
            self.assertTrue(Path(result["path"]).is_file())
            self.assertIn("已改用带时间戳文件", result["notice"])

    def test_quotation_defaults_keep_contract_model_when_order_has_no_device_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "ledger.db"))
            state = api.load_state()
            state["data"]["合同订单"] = [{
                "记录ID": "contract-1", "JOB No": "26BS009",
                "客户": "客户A", "设备型号": "KT1000FI", "总台数": 0,
            }]
            api.save_data(state["data"], state["rules"])

            defaults = api.quotation_defaults("26BS009")

            self.assertEqual(defaults["items"], [{
                "model": "KT1000FI", "description": "", "quantity": 1,
                "unit": "台", "unit_price": 0,
            }])

    def test_quotation_subject_uses_every_model_found_in_device_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "ledger.db"))
            state = api.load_state()
            state["data"]["合同订单"] = [{
                "记录ID": "contract-1", "JOB No": "26BS008", "客户": "客户A",
                "设备型号": "KT1000FI",
            }]
            state["data"]["发货批次"] = [{
                "记录ID": "ship-1", "JOB No": "26BS008", "发货批次": "1",
            }]
            state["data"]["设备台账"] = [
                {"记录ID": "dev-1", "JOB No": "26BS008", "设备型号": "KT1000FI",
                 "未税单价": 100, "是否无偿": "否", "发货批次": "1"},
                {"记录ID": "dev-2", "JOB No": "26BS008", "设备型号": "KT1000EPS-C300",
                 "未税单价": 200, "是否无偿": "否", "发货批次": "1"},
            ]
            api.save_data(state["data"], state["rules"])

            defaults = api.quotation_defaults("26BS008")

            self.assertEqual(defaults["subject"], "KT1000FI / KT1000EPS-C300")


if __name__ == "__main__":
    unittest.main()
