import json
import os
import sqlite3
import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

import core
import database
import quotation


def sample_data():
    data = core.empty_data()
    data["合同订单"] = [{
        "记录ID": "contract-1",
        "JOB No": "26BS001",
        "客户": "原客户",
        "币种": "RMB",
        "关联合同": ["remote-link"],
    }]
    data["付款条件"] = [{
        "记录ID": "term-1",
        "JOB No": "26BS001",
        "款类": "预付款",
        "比例%": 100,
        "账期天数": 0,
        "说明": "全额预付",
    }]
    data["发货批次"] = [{
        "记录ID": "shipment-1",
        "JOB No": "26BS001",
        "发货批次": "1",
        "出荷日": "2026-08-01",
    }]
    data["设备台账"] = [{
        "记录ID": "device-1",
        "JOB No": "26BS001",
        "设备型号": "KT1000",
        "製造番号": "26BS001-001",
        "機番": "A1",
        "未税单价": 100,
        "是否无偿": "否",
        "发货批次": "1",
    }]
    return data


class DatabaseTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.db = self.root / "ledger.db"
        self.rules = {
            "临近天数": 30,
            "金额容差": 0.01,
            "未验收待确认": True,
            "发票异常待确认": True,
        }

    def tearDown(self):
        self.tmp.cleanup()

    def test_coverage_rounding_does_not_assign_residual_to_free_device(self):
        data = sample_data()
        prototype = dict(data["设备台账"][0])
        data["设备台账"] = [
            {**prototype, "记录ID": "d1", "製造番号": "A", "未税单价": 100},
            {**prototype, "记录ID": "d2", "製造番号": "B", "未税单价": 100},
            {**prototype, "记录ID": "d3", "製造番号": "C", "未税单价": 100},
            {**prototype, "记录ID": "d4", "製造番号": "D", "未税单价": 0, "是否无偿": "是"},
        ]
        data["回款记录"] = [{"记录ID": "p1", "JOB No": "26BS001", "款类": "预付款",
                           "回款日": "2026-09-01", "含税金额": 1, "覆盖批次": "1"}]
        database.save_database(self.db, data, self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            rows = dict(conn.execute('SELECT device_id, allocated_amount FROM "回款记录_设备关联"'))
        self.assertEqual(rows["d4"], 0)
        self.assertEqual(round(sum(rows.values()), 2), 1)

    def test_coverage_tampering_is_detected_even_when_foreign_keys_are_valid(self):
        data = sample_data()
        data["回款记录"] = [{"记录ID": "p1", "JOB No": "26BS001", "款类": "预付款",
                           "回款日": "2026-09-01", "含税金额": 10, "覆盖批次": "1"}]
        database.save_database(self.db, data, self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            conn.execute('UPDATE "回款记录_设备关联" SET allocated_amount=99')
            conn.commit()
        status = database.verify_audit_chain(self.db)
        self.assertFalse(status["ok"])
        self.assertTrue(status["chain_ok"])
        self.assertTrue(status["business_state_ok"])
        self.assertFalse(status["relations_ok"])
        with self.assertRaises(database.DatabaseValidationError):
            database.save_database(self.db, data, self.rules, backup=False)

    def test_audit_distinguishes_valid_hash_chain_from_derived_allocation_mismatch(self):
        data = sample_data()
        data["设备台账"].append({
            **data["设备台账"][0], "记录ID": "device-2", "製造番号": "26BS001-002",
            "未税单价": 300,
        })
        data["回款记录"] = [{"记录ID": "p1", "JOB No": "26BS001", "款类": "预付款",
                           "回款日": "2026-09-01", "含税金额": 100, "覆盖批次": "1"}]
        database.save_database(self.db, data, self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            conn.execute('UPDATE "回款记录_设备关联" SET allocated_amount=50')
            conn.commit()

        status = database.verify_audit_chain(self.db)

        self.assertFalse(status["ok"])
        self.assertTrue(status["chain_ok"])
        self.assertTrue(status["business_state_ok"])
        self.assertFalse(status["relations_ok"])
        self.assertIn("设备关联或分摊金额", status["error"])

    def test_financial_coverage_has_stable_ids_foreign_keys_and_exact_total(self):
        data = sample_data()
        data["回款记录"] = [{"记录ID": "p1", "JOB No": "26BS001", "款类": "预付款",
                           "回款日": "2026-09-01", "含税金额": 33.33, "覆盖批次": "1"}]
        database.save_database(self.db, data, self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            rows = conn.execute('SELECT financial_id, device_id, allocated_amount FROM "回款记录_设备关联"').fetchall()
            self.assertEqual(rows, [("p1", "device-1", 33.33)])
            self.assertEqual(conn.execute("PRAGMA foreign_key_check").fetchall(), [])
            conn.execute("PRAGMA foreign_keys=ON")
            with self.assertRaises(sqlite3.IntegrityError):
                conn.execute('INSERT INTO "回款记录_设备关联" VALUES("bad", "device-1", 1)')
        coverage = database.get_financial_coverage(self.db, "回款记录", customer="原客户")
        self.assertEqual(coverage[0]["allocated_amount"], 33.33)
        self.assertEqual(coverage[0]["job_no"], "26BS001")
        self.assertEqual(database.get_financial_coverage(self.db, "回款记录", customer="不存在"), [])
        data["回款记录"] = []
        database.save_database(self.db, data, self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM "回款记录_设备关联"').fetchone()[0], 0)

    def test_audit_detects_business_table_edit_without_log_edit(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        self.assertTrue(database.verify_audit_chain(self.db)["ok"])
        with closing(sqlite3.connect(self.db)) as conn:
            conn.execute('UPDATE "设备台账" SET "未税单价"=999')
            conn.commit()
        status = database.verify_audit_chain(self.db)
        self.assertFalse(status["ok"])
        self.assertIn("业务数据", status["error"])
        with self.assertRaises(database.DatabaseValidationError):
            database.save_database(self.db, database.load_database(self.db), self.rules, backup=False)
        self.assertFalse(database.verify_audit_chain(self.db)["ok"])

    def test_financial_facts_without_terms_are_saved_with_warning(self):
        data = sample_data()
        data["付款条件"] = []
        data["开票记录"] = [{"记录ID": "i1", "JOB No": "26BS001", "款类": "预付款",
                           "开票日": "2026-09-03", "含税金额": 30, "状态": "已开", "覆盖批次": "1"}]
        data["回款记录"] = [{"记录ID": "p1", "JOB No": "26BS001", "款类": "预付款",
                           "回款日": "2026-09-02", "含税金额": 30, "覆盖批次": "1"}]
        result = database.save_database(self.db, data, backup=False)
        self.assertTrue(any(issue["severity"] == "warning" and "付款条件未配置" in issue["msg"] for issue in result["issues"]))
        loaded = database.load_database(self.db)
        self.assertEqual(loaded["回款记录"][0]["含税金额"], 30)
        self.assertEqual(loaded["开票记录"][0]["应收回款日"], "")

    def test_audit_filters_are_applied_before_limit(self):
        data = sample_data()
        database.save_database(self.db, data, self.rules, backup=False,
                               audit_context={"operator_name": "早期操作员", "source": "manual_save"})
        data["合同订单"][0]["备注"] = "later"
        database.save_database(self.db, data, self.rules, backup=False,
                               audit_context={"operator_name": "后来操作员", "source": "manual_save"})
        result = database.get_audit_events(self.db, {"operator_name": "早期操作员"}, limit=1)
        self.assertEqual(len(result["events"]), 1)
        self.assertEqual(result["events"][0]["operator_name"], "早期操作员")
        result = database.get_audit_events(self.db, {"job_no": "26BS001"}, limit=1)
        self.assertEqual(result["total_matched"], 2)
        self.assertTrue(result["truncated"])
        page = database.get_audit_events(self.db, {"job_no": "26BS001"}, limit=1, offset=1)
        self.assertEqual(page["events"][0]["operator_name"], "早期操作员")
        self.assertFalse(page["has_more"])
        self.assertNotEqual(page["events"][0]["event_id"], result["events"][0]["event_id"])
        complete = database.get_audit_events(self.db, {"job_no": "26BS001"}, limit=None)
        self.assertEqual(len(complete["events"]), 2)
        self.assertFalse(complete["truncated"])

    def test_json_migration_is_relational_and_preserves_unknown_fields(self):
        source = self.root / "ledger.records.json"
        payload = {"tables": core.TABLES, "version": 1, "预警规则": self.rules}
        payload.update(sample_data())
        source.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

        result = database.migrate_json_to_database(source, self.db)

        self.assertEqual(result["revision"], 1)
        loaded = database.load_database(self.db)
        self.assertEqual(loaded["合同订单"][0]["关联合同"], ["remote-link"])
        self.assertEqual(database.get_rules(self.db), self.rules)
        with closing(sqlite3.connect(self.db)) as conn:
            conn.row_factory = sqlite3.Row
            tables = {row[0] for row in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            )}
            self.assertTrue(set(core.TABLES).issubset(tables))
            self.assertEqual(conn.execute("PRAGMA foreign_key_check").fetchall(), [])
        audit = database.get_audit_events(self.db)
        self.assertEqual(audit["events"], [])
        self.assertTrue(audit["chain"]["ok"])
        self.assertEqual(audit["chain"]["start_revision"], 1)

    def test_audit_records_insert_update_delete_and_operator_context(self):
        context = {
            "operator_name": "测试员", "source": "manual_save",
            "actions": ["new_order"], "app_version": "1.5.0",
            "platform": "test", "hostname": "unit-test",
        }
        first = database.save_database(
            self.db, sample_data(), self.rules, backup=False, audit_context=context
        )
        self.assertGreater(first["audit_change_count"], 0)

        changed = sample_data()
        changed["合同订单"][0]["客户"] = "新客户"
        changed["设备台账"] = []
        changed["开票记录"] = [{
            "记录ID": "invoice-1", "JOB No": "26BS001", "款类": "预付款",
            "开票日": "2026-08-10", "状态": "已开", "含税金额": 113,
            "覆盖批次": "1", "覆盖製造番号": "",
        }]
        second = database.save_database(
            self.db, changed, self.rules, backup=False,
            expected_revision=first["revision"],
            audit_context={**context, "actions": ["grid_edit", "add_invoice", "delete_row"]},
        )
        audit = database.get_audit_events(self.db)
        self.assertTrue(audit["chain"]["ok"])
        self.assertEqual(len(audit["events"]), 2)
        latest = audit["events"][0]
        self.assertEqual(latest["revision"], second["revision"])
        self.assertEqual(latest["operator_name"], "测试员")
        self.assertIn("add_invoice", latest["actions"])
        changes = latest["changes"]
        self.assertTrue(any(x["operation"] == "update" and x["field_name"] == "客户"
                            and x["old_value"] == "原客户" and x["new_value"] == "新客户"
                            for x in changes))
        self.assertTrue(any(x["operation"] == "delete" and x["table_name"] == "设备台账"
                            for x in changes))
        self.assertTrue(any(x["operation"] == "insert" and x["table_name"] == "开票记录"
                            for x in changes))
        exported = self.root / "audit.xlsx"
        database.export_audit_xlsx(exported, audit["events"])
        with closing(load_workbook(exported, read_only=True)) as workbook:
            self.assertEqual(workbook["审计记录"]["A1"].value, "时间")
            self.assertGreater(workbook["审计记录"].max_row, 1)

    def test_noop_save_does_not_create_audit_event(self):
        first = database.save_database(self.db, sample_data(), self.rules, backup=False)
        event_count = len(database.get_audit_events(self.db)["events"])

        second = database.save_database(
            self.db, database.load_database(self.db), self.rules, backup=False,
            expected_revision=first["revision"],
        )

        self.assertEqual(second["audit_change_count"], 0)
        self.assertEqual(len(database.get_audit_events(self.db)["events"]), event_count)

    def test_existing_database_gets_baseline_without_legacy_backfill(self):
        first = database.save_database(self.db, sample_data(), self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            for trigger in (
                "audit_event_no_update", "audit_event_no_delete",
                "audit_change_no_update", "audit_change_no_delete",
            ):
                conn.execute(f'DROP TRIGGER IF EXISTS "{trigger}"')
            conn.execute("DROP TABLE _audit_change")
            conn.execute("DROP TABLE _audit_event")
            conn.execute("DELETE FROM _meta WHERE key LIKE 'audit_%'")
            conn.commit()

        info = database.get_database_info(self.db)
        audit = database.get_audit_events(self.db)

        self.assertEqual(info["revision"], first["revision"])
        self.assertEqual(info["audit_start_revision"], first["revision"])
        self.assertEqual(audit["events"], [])
        self.assertTrue(audit["chain"]["ok"])
        self.assertEqual(len(database.load_database(self.db)["合同订单"]), 1)

    def test_failed_save_does_not_append_audit(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        before = database.get_audit_events(self.db)
        broken = sample_data()
        broken["合同订单"].append({
            "记录ID": "duplicate-job", "JOB No": "26BS001", "客户": "冲突"
        })

        with self.assertRaises(database.DatabaseValidationError):
            database.save_database(self.db, broken, self.rules, backup=False)

        after = database.get_audit_events(self.db)
        self.assertEqual(len(after["events"]), len(before["events"]))
        self.assertEqual(after["chain"]["head"], before["chain"]["head"])

    def test_audit_hash_chain_detects_direct_tampering(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        self.assertTrue(database.verify_audit_chain(self.db)["ok"])
        with closing(sqlite3.connect(self.db)) as conn:
            with self.assertRaises(sqlite3.IntegrityError):
                conn.execute(
                    "UPDATE _audit_change SET new_value_json=? WHERE change_id=(SELECT MIN(change_id) FROM _audit_change)",
                    ('"被阻止"',),
                )
            conn.rollback()
            conn.execute("DROP TRIGGER audit_change_no_update")
            conn.execute(
                "UPDATE _audit_change SET new_value_json=? WHERE change_id=(SELECT MIN(change_id) FROM _audit_change)",
                ('"被篡改"',),
            )
            conn.commit()

        status = database.verify_audit_chain(self.db)
        self.assertFalse(status["ok"])
        self.assertIn("已被改变", status["error"])

    def test_audit_marks_backend_normalization_and_ignores_derived_fields(self):
        old = sample_data()
        old["合同订单"][0]["总台数"] = 99
        old["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 50,
            "覆盖批次": "1;不存在批次", "覆盖製造番号": "26BS001-001",
        }]
        requested = core.normalize(old)
        prepared = core.derive(old)

        changes = database._audit_changes(
            core.normalize(old), prepared, self.rules, self.rules,
            requested_data=requested,
        )

        coverage = next(x for x in changes if x["field_name"] == "覆盖批次")
        self.assertEqual(coverage["origin"], "system_recompute")
        self.assertFalse(any(x["field_name"] == "总台数" for x in changes))

    def test_invalid_orphan_is_rejected_without_changing_database(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        original_revision = database.get_revision(self.db)
        broken = sample_data()
        broken["设备台账"].append({
            "记录ID": "device-orphan",
            "JOB No": "26BS999",
            "设备型号": "X",
            "製造番号": "X-1",
            "发货批次": "1",
        })

        with self.assertRaises(database.DatabaseValidationError):
            database.save_database(self.db, broken, self.rules, backup=False)

        self.assertEqual(database.get_revision(self.db), original_revision)
        self.assertEqual(len(database.load_database(self.db)["设备台账"]), 1)

    def test_editable_workbook_previews_and_applies_add_update_delete(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        book = self.root / "editable.xlsx"
        database.export_editable_workbook(self.db, book)
        wb = load_workbook(book)

        contracts = wb["合同订单"]
        headers = {cell.value: cell.column for cell in contracts[1]}
        contracts.cell(2, headers["客户"], "新客户")

        devices = wb["设备台账"]
        device_headers = {cell.value: cell.column for cell in devices[1]}
        devices.delete_rows(2, 1)
        new_row = devices.max_row + 1
        devices.cell(new_row, device_headers["JOB No"], "26BS001")
        devices.cell(new_row, device_headers["设备型号"], "KT2000")
        devices.cell(new_row, device_headers["製造番号"], "26BS001-002")
        devices.cell(new_row, device_headers["機番"], "A2")
        devices.cell(new_row, device_headers["未税单价"], 200)
        devices.cell(new_row, device_headers["是否无偿"], "否")
        devices.cell(new_row, device_headers["发货批次"], "1")
        wb.save(book)

        prepared = database.prepare_editable_import(self.db, book)

        self.assertFalse(prepared.stale)
        self.assertEqual(prepared.action_counts["新增"], 1)
        self.assertEqual(prepared.action_counts["删除"], 1)
        self.assertGreaterEqual(prepared.action_counts["修改"], 1)
        result = database.apply_editable_import(
            self.db, prepared,
            audit_context={
                "operator_name": "导入员", "source": "xlsx_import",
                "actions": ["xlsx_confirmed_import"],
            },
        )
        self.assertEqual(result["revision"], 2)
        self.assertTrue(Path(result["backup"]).is_file())
        loaded = database.load_database(self.db)
        self.assertEqual(loaded["合同订单"][0]["客户"], "新客户")
        self.assertEqual(loaded["合同订单"][0]["关联合同"], ["remote-link"])
        self.assertEqual(loaded["设备台账"][0]["製造番号"], "26BS001-002")
        audit = database.get_audit_events(self.db)
        self.assertEqual(audit["events"][0]["source"], "xlsx_import")
        self.assertEqual(audit["events"][0]["operator_name"], "导入员")
        self.assertTrue({"insert", "update", "delete"}.issubset(
            {change["operation"] for change in audit["events"][0]["changes"]}
        ))

    def test_stale_workbook_cannot_be_applied(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        book = self.root / "editable.xlsx"
        database.export_editable_workbook(self.db, book)
        newer = sample_data()
        newer["合同订单"][0]["客户"] = "数据库中的新值"
        database.save_database(self.db, newer, self.rules, backup=False)

        prepared = database.prepare_editable_import(self.db, book)

        self.assertTrue(prepared.stale)
        with self.assertRaises(database.StaleImportError):
            database.apply_editable_import(self.db, prepared)

    def test_unrevisioned_database_change_after_preview_is_rejected(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        book = self.root / "editable.xlsx"
        database.export_editable_workbook(self.db, book)
        prepared = database.prepare_editable_import(self.db, book)
        with closing(sqlite3.connect(self.db)) as conn:
            conn.execute('UPDATE "合同订单" SET "客户" = ? WHERE "JOB No" = ?',
                         ("外部直接修改", "26BS001"))
            conn.commit()

        with self.assertRaises(database.StaleImportError):
            database.apply_editable_import(self.db, prepared)

    def test_same_size_and_timestamp_workbook_change_after_preview_is_rejected(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        book = self.root / "editable.xlsx"
        database.export_editable_workbook(self.db, book)
        prepared = database.prepare_editable_import(self.db, book)
        stat = book.stat()
        content = bytearray(book.read_bytes())
        content[20] ^= 1
        book.write_bytes(content)
        os.utime(book, ns=(stat.st_atime_ns, stat.st_mtime_ns))
        with self.assertRaises(database.StaleImportError):
            database.apply_editable_import(self.db, prepared)

    def test_deleted_record_preview_includes_its_field_values(self):
        before = sample_data()
        after = core.empty_data()
        changes, _, _ = database._diff_data(before, after)
        contract = next(change for change in changes if change["table"] == "合同订单")
        job = next(field for field in contract["fields"] if field["field"] == "JOB No")
        self.assertEqual(job["before"], "26BS001")
        self.assertEqual(job["after"], "")

    def test_editable_export_rejects_unaudited_business_data_changes(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            conn.execute('UPDATE "合同订单" SET "客户" = ?', ("未经审计修改",))
            conn.commit()
        book = self.root / "editable.xlsx"
        with self.assertRaises(database.DatabaseValidationError):
            database.export_editable_workbook(self.db, book)
        self.assertFalse(book.exists())

    def test_multi_table_load_keeps_snapshot_when_another_connection_commits(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        original_reader = database._data_from_connection

        def concurrent_read(conn):
            self.assertTrue(conn.in_transaction)
            with closing(sqlite3.connect(self.db)) as writer:
                writer.execute('UPDATE "合同订单" SET "客户" = ?', ("并发新版本",))
                writer.commit()
            return original_reader(conn)

        with mock.patch.object(database, "_data_from_connection", side_effect=concurrent_read):
            loaded = database.load_database(self.db)
        self.assertEqual(loaded["合同订单"][0]["客户"], "原客户")
        self.assertEqual(database.load_database(self.db)["合同订单"][0]["客户"], "并发新版本")

    def test_formula_cells_are_rejected(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        book = self.root / "editable.xlsx"
        database.export_editable_workbook(self.db, book)
        wb = load_workbook(book)
        ws = wb["合同订单"]
        headers = {cell.value: cell.column for cell in ws[1]}
        ws.cell(2, headers["客户"], "=1+1")
        wb.save(book)

        with self.assertRaises(database.SpreadsheetFormatError):
            database.prepare_editable_import(self.db, book)

    def test_existing_database_is_migrated_when_schema_adds_customer_columns(self):
        database.save_database(self.db, sample_data(), self.rules, backup=False)
        with closing(sqlite3.connect(self.db)) as conn:
            conn.execute('ALTER TABLE "付款条件" DROP COLUMN "客户"')
            conn.commit()

        loaded = database.load_database(self.db)

        self.assertIn("客户", loaded["付款条件"][0])

    def test_editable_import_propagates_relational_key_renames(self):
        data = sample_data()
        data["开票记录"] = [{
            "记录ID": "invoice-1", "JOB No": "26BS001", "款类": "预付款",
            "开票日": "2026-08-01", "状态": "已开", "含税金额": 113,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
            "账期天数": 10,
        }]
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 50,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
        }]
        database.save_database(self.db, data, self.rules, backup=False)
        book = self.root / "editable.xlsx"
        database.export_editable_workbook(self.db, book)
        wb = load_workbook(book)

        edits = {
            "合同订单": {"JOB No": "26BS002"},
            "付款条件": {"款类": "发货款"},
            "发货批次": {"发货批次": "2"},
            "设备台账": {"製造番号": "26BS002-001"},
        }
        for table, values in edits.items():
            ws = wb[table]
            headers = {cell.value: cell.column for cell in ws[1]}
            for field, value in values.items():
                ws.cell(2, headers[field], value)
        wb.save(book)

        prepared = database.prepare_editable_import(self.db, book)

        for table in core.TABLES:
            self.assertTrue(all(r["JOB No"] == "26BS002" for r in prepared.data[table]))
        self.assertEqual(prepared.data["设备台账"][0]["发货批次"], "2")
        for table in ("开票记录", "回款记录"):
            self.assertEqual(prepared.data[table][0]["款类"], "发货款")
            self.assertEqual(prepared.data[table][0]["覆盖批次"], "2")
            self.assertEqual(prepared.data[table][0]["覆盖製造番号"], "26BS002-001")
        database.apply_editable_import(self.db, prepared)
        changes = database.get_audit_events(self.db)["events"][0]["changes"]
        self.assertTrue(any(
            change["table_name"] != "合同订单"
            and change["field_name"] == "JOB No"
            and change["origin"] == "association_sync"
            for change in changes
        ))

    def test_quotations_are_relational_audited_and_queryable_by_customer_model(self):
        initial = database.save_database(
            self.db, sample_data(), self.rules, backup=False,
            reason="database_created",
        )
        context = {
            "operator_name": "报价员", "source": "quotation_save",
            "actions": ["create_quotation"], "app_version": "test",
        }
        first = database.save_quotation(
            self.db,
            {
                "quote_no": "BJ-2026-001", "quote_date": "2026-09-01",
                "customer": "原客户", "source_job_no": "26BS001",
                "currency": "RMB", "tax_rate": 13, "status": "已报价",
                "items": [{
                    "model": "KT1000", "description": "测试设备",
                    "quantity": 2, "unit": "台", "unit_price": 100,
                }],
            },
            expected_revision=initial["revision"], audit_context=context, backup=False,
        )
        second = database.save_quotation(
            self.db,
            {
                "quote_no": "BJ-2026-002", "quote_date": "2026-09-02",
                "customer": "原客户", "currency": "RMB", "tax_rate": 13,
                "items": [{
                    "model": "KT1000", "quantity": 1,
                    "unit": "台", "unit_price": 120,
                }],
            },
            expected_revision=first["revision"], audit_context=context, backup=False,
        )

        self.assertEqual(first["quotation"]["subtotal"], 200)
        self.assertEqual(first["quotation"]["tax_total"], 26)
        self.assertEqual(first["quotation"]["grand_total"], 226)
        self.assertEqual(len(database.list_quotations(self.db)), 2)
        history = database.quotation_history(
            self.db, " 原客户 ", "kt1000",
            exclude_quote_id=second["quotation"]["quote_id"],
        )
        self.assertEqual([row["quote_no"] for row in history], ["BJ-2026-001"])
        self.assertEqual(history[0]["unit_price"], 100)
        self.assertEqual(history[0]["quantity"], 2)
        self.assertEqual(
            database.get_quotation(self.db, first["quotation"]["quote_id"])["items"][0]["model"],
            "KT1000",
        )
        audit = database.get_audit_events(self.db)
        self.assertTrue(audit["chain"]["ok"])
        self.assertEqual(audit["events"][0]["source"], "quotation_save")
        self.assertTrue(any(
            change["table_name"] == "报价明细" and change["operation"] == "insert"
            for change in audit["events"][0]["changes"]
        ))

    def test_invalid_quotation_does_not_change_database_revision(self):
        initial = database.save_database(
            self.db, sample_data(), self.rules, backup=False,
            reason="database_created",
        )

        with self.assertRaises(database.QuotationValidationError):
            database.save_quotation(
                self.db,
                {"customer": "原客户", "quote_date": "2026-09-01", "items": []},
                expected_revision=initial["revision"], backup=False,
            )

        self.assertEqual(database.get_revision(self.db), initial["revision"])

    def test_custom_warranty_is_saved_reusable_and_exported(self):
        initial = database.save_database(
            self.db, sample_data(), self.rules, backup=False,
            reason="database_created",
        )
        warranty = "2 years warranty after final acceptance"
        saved = database.save_quotation(self.db, {
            "quote_no": "CUSTOM-WARRANTY", "quote_date": "2026-10-08",
            "customer": "测试客户", "warranty": warranty,
            "items": [{"model": "KT1000FA", "quantity": 2, "unit_price": 260000}],
        }, expected_revision=initial["revision"], backup=False,
            audit_context={"source": "quotation_save"})
        reopened = database.get_quotation(self.db, saved["quotation"]["quote_id"])
        self.assertEqual(reopened["warranty"], warranty)
        for language in ("zh", "en"):
            self.assertIn(warranty, database.quotation_options(self.db, "测试客户", language)["warranty_options"])
        output = self.root / "quotation.xlsx"
        quotation.export_quotation_xlsx(reopened, output)
        sheet = load_workbook(output)["Quotation"]
        warranty_row = next(cell.row for cell in sheet["A"] if cell.value == "Warranty")
        self.assertEqual(sheet.cell(warranty_row, 3).value, warranty)
        self.assertEqual(database.get_revision(self.db), saved["revision"])
        self.assertTrue(database.verify_audit_chain(self.db)["ok"])

    def test_quotation_options_prioritize_customer_and_delete_is_audited(self):
        initial = database.save_database(
            self.db, sample_data(), self.rules, backup=False,
            reason="database_created",
        )
        terms = [
            {"记录ID": "term-a", "JOB No": "26BS001", "款类": "预付款", "比例%": 100,
             "账期天数": 0, "触发条件": "合同生效后", "说明": "客户A预付款"},
            {"记录ID": "term-b", "JOB No": "26BS002", "款类": "发货款", "比例%": 100,
             "账期天数": 30, "触发条件": "货到签收后", "说明": "其他客户发货款"},
        ]
        data = sample_data()
        data["合同订单"] = [
            {"记录ID": "contract-a", "JOB No": "26BS001", "客户": "客户A"},
            {"记录ID": "contract-b", "JOB No": "26BS002", "客户": "其他客户"},
        ]
        data["付款条件"] = terms
        database.save_database(self.db, data, self.rules, expected_revision=initial["revision"], backup=False)
        saved = database.save_quotation(self.db, {
            "customer": "客户A", "issuer_key": "japan",
            "items": [{"model": "KT1000", "quantity": 1, "unit_price": 10}],
            "payment_items": [{"kind": "预付款", "ratio": 30, "trigger": "合同生效后"}],
        }, expected_revision=2, backup=False, audit_context={"source": "quotation_save"})
        options = database.quotation_options(self.db, "客户A")
        self.assertEqual(options["default_warranty"], database.DEFAULT_WARRANTY)
        self.assertEqual(options["issuer_presets"][1]["key"], "japan")
        self.assertEqual(options["payment_options"][0]["customer"], "客户A")
        self.assertEqual(database.quotation_history(self.db, "", "KT1000")[0]["customer"], "客户A")
        deleted = database.delete_quotation(self.db, saved["quotation"]["quote_id"], expected_revision=saved["revision"], backup=False, audit_context={"source": "quotation_delete"})
        self.assertEqual(deleted["revision"], saved["revision"] + 1)
        self.assertEqual(deleted["audit_change_count"], 3)
        self.assertTrue(database.verify_audit_chain(self.db)["ok"])


class CoreReliabilityTests(unittest.TestCase):
    def test_validation_catches_duplicate_contract_blank_child_and_invalid_date(self):
        data = sample_data()
        data["合同订单"].append({"记录ID": "contract-2", "JOB No": "26BS001"})
        data["回款记录"].append({"记录ID": "payment-1", "JOB No": ""})
        data["设备台账"][0]["质保开始日"] = "2026-99-99"

        messages = [issue["msg"] for issue in core.validate(data)]

        self.assertTrue(any("合同 JOB No 重复" in msg for msg in messages))
        self.assertTrue(any("缺少 JOB No" in msg for msg in messages))
        self.assertTrue(any("不是有效日期" in msg for msg in messages))

    def test_validation_rejects_invalid_select_and_coverage_references(self):
        data = sample_data()
        data["开票记录"] = [{
            "记录ID": "invoice-1", "JOB No": "26BS001", "款类": "未知款类",
            "覆盖批次": "2", "覆盖製造番号": "26BS001-999",
        }]

        messages = [issue["msg"] for issue in core.validate(data)]

        self.assertTrue(any("值不在允许列表" in msg for msg in messages))
        self.assertTrue(any("不存在的批次" in msg for msg in messages))
        self.assertTrue(any("不存在的製造番号" in msg for msg in messages))

    def test_transaction_kind_must_belong_to_same_job_payment_terms(self):
        data = sample_data()
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "验收款",
            "回款日": "2026-08-05", "含税金额": 100,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
        }]

        issues = core.validate(core.derive(data))

        self.assertTrue(any(
            issue["severity"] == "error" and "不在该 JOB 的付款条件中" in issue["msg"]
            for issue in issues
        ))

    def test_blank_payment_placeholder_does_not_fail_ratio_validation(self):
        data = sample_data()
        data["付款条件"] = [{"记录ID": "placeholder", "JOB No": "26BS001"}]

        issues = core.validate(data)

        self.assertFalse(any("付款条件比例合计" in issue["msg"] for issue in issues))

    def test_meaningful_payment_with_devices_requires_coverage(self):
        data = sample_data()
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 100,
            "覆盖批次": "", "覆盖製造番号": "",
        }]

        issues = core.validate(core.derive(data))

        self.assertTrue(any(
            issue["severity"] == "error" and "回款必须选择覆盖批次或设备" in issue["msg"]
            for issue in issues
        ))

    def test_blank_payment_placeholder_and_no_device_payment_allow_blank_coverage(self):
        placeholder = sample_data()
        placeholder["回款记录"] = [{"\u8bb0\u5f55ID": "payment-1", "JOB No": "26BS001"}]
        self.assertFalse(any(
            "回款必须选择覆盖批次或设备" in issue["msg"]
            for issue in core.validate(core.derive(placeholder))
        ))

        no_device = sample_data()
        no_device["设备台账"] = []
        no_device["发货批次"] = []
        no_device["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 100,
        }]
        self.assertFalse(any(
            "回款必须选择覆盖批次或设备" in issue["msg"]
            for issue in core.validate(core.derive(no_device))
        ))

    def test_customer_and_payment_status_fields_are_derived(self):
        data = sample_data()
        data["开票记录"] = [{
            "记录ID": "invoice-1", "JOB No": "26BS001", "款类": "预付款",
            "开票日": "2026-08-01", "状态": "已开", "含税金额": 113,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
            "账期天数": 10,
        }]
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-15", "含税金额": 50,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
        }]

        derived = core.derive(data)

        for table in ("付款条件", "设备台账", "发货批次", "开票记录", "回款记录"):
            self.assertEqual(derived[table][0]["客户"], "原客户")
        self.assertEqual(derived["开票记录"][0]["回款状态"], "部分回款")
        payment = derived["回款记录"][0]
        self.assertEqual(payment["对应应收回款日"], "2026-08-11")
        self.assertEqual(payment["是否超期"], "是")
        self.assertEqual(payment["超期天数"], 4)

    def test_warranty_invoice_and_payment_due_dates_use_warranty_end(self):
        data = core.empty_data()
        data["合同订单"] = [{"记录ID": "contract-1", "JOB No": "26BS001", "客户": "客户"}]
        data["付款条件"] = [{
            "记录ID": "term-1", "JOB No": "26BS001", "款类": "质保款",
            "比例%": 10, "账期天数": 30, "触发条件": "质保期满后",
        }]
        data["发货批次"] = [{"记录ID": "shipment-1", "JOB No": "26BS001", "发货批次": "1"}]
        data["设备台账"] = [{
            "记录ID": "device-1", "JOB No": "26BS001", "製造番号": "26BS001-001",
            "未税单价": 100, "是否无偿": "否", "发货批次": "1",
            "质保开始日": "2098-01-01", "质保结束日": "2099-12-31",
        }]
        data["开票记录"] = [{
            "记录ID": "invoice-1", "JOB No": "26BS001", "款类": "质保款",
            "开票日": "2020-01-01", "状态": "已开", "含税金额": 5.65,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001", "账期天数": 0,
        }]
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "质保款",
            "回款日": "2020-01-02", "含税金额": 1,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
        }]

        derived = core.derive(data)

        self.assertEqual(derived["开票记录"][0]["应收回款日"], "2100-01-30")
        self.assertEqual(derived["开票记录"][0]["回款状态"], "部分回款")
        payment = derived["回款记录"][0]
        self.assertEqual(payment["对应应收回款日"], "2100-01-30")
        self.assertEqual(payment["是否超期"], "否")
        self.assertEqual(payment["超期天数"], 0)

    def test_batch_coverage_count_includes_devices_without_serial_numbers(self):
        data = sample_data()
        data["设备台账"].append({
            "记录ID": "device-blank", "JOB No": "26BS001",
            "设备型号": "KT1000", "製造番号": "", "機番": "A2",
            "未税单价": 100, "是否无偿": "否", "发货批次": "1",
        })
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 226,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
        }]

        derived = core.derive(data)

        self.assertEqual(derived["回款记录"][0]["覆盖台数"], 2)

    def test_overlapping_invoices_use_cumulative_amount_for_payment_status(self):
        data = sample_data()
        data["开票记录"] = [
            {
                "记录ID": "invoice-1", "JOB No": "26BS001", "款类": "预付款",
                "开票日": "2026-08-01", "状态": "已开", "含税金额": 50,
                "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
            },
            {
                "记录ID": "invoice-2", "JOB No": "26BS001", "款类": "预付款",
                "开票日": "2026-08-02", "状态": "已开", "含税金额": 63,
                "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
            },
        ]
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 70,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
        }]

        derived = core.derive(data)

        self.assertEqual(
            [row["回款状态"] for row in derived["开票记录"]],
            ["部分回款", "部分回款"],
        )

    def test_device_batch_change_recomputes_transaction_coverage_batch(self):
        data = sample_data()
        data["发货批次"].append({
            "记录ID": "shipment-2", "JOB No": "26BS001", "发货批次": "2",
        })
        data["设备台账"][0]["发货批次"] = "2"
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 100,
            "覆盖批次": "1", "覆盖製造番号": "26BS001-001",
        }]

        derived = core.derive(data)

        self.assertEqual(derived["回款记录"][0]["覆盖批次"], "2")

    def test_transfer_serial_keeps_ambiguous_coverage_batches(self):
        data = sample_data()
        data["发货批次"].append({
            "记录ID": "shipment-2", "JOB No": "26BS001", "发货批次": "2",
        })
        data["设备台账"][0].update({
            "製造番号": "26BS001-001→26BS002-001", "发货批次": "1",
        })
        data["设备台账"].append({
            "记录ID": "device-2", "JOB No": "26BS001", "製造番号": "26BS001-001",
            "设备型号": "KT1000", "未税单价": 100, "是否无偿": "否",
            "发货批次": "2",
        })
        data["回款记录"] = [{
            "记录ID": "payment-1", "JOB No": "26BS001", "款类": "预付款",
            "回款日": "2026-08-05", "含税金额": 200,
            "覆盖批次": "1;2", "覆盖製造番号": "26BS001-001→26BS002-001",
        }]

        derived = core.derive(data)

        self.assertEqual(derived["回款记录"][0]["覆盖批次"], "1;2")

    def test_excel_text_formula_is_escaped(self):
        self.assertEqual(core._exp_val("=HYPERLINK(\"bad\")", core.TEXT),
                         "'=HYPERLINK(\"bad\")")


    def test_schema_upgrade_creates_pre_migration_backup(self):
        import sqlite3
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "upgrade.db"
            database.save_database(path, sample_data(), backup=False, reason="database_created")
            conn = sqlite3.connect(path)
            try:
                conn.execute("PRAGMA user_version = 5")
                conn.execute(
                    "UPDATE _meta SET value='5' WHERE key='schema_version'"
                )
                conn.commit()
            finally:
                conn.close()
            before = path.read_bytes()
            info = database.get_database_info(path)
            self.assertEqual(info["integrity"], "ok")
            backups = sorted((Path(td) / "备份").glob(f"*_pre_schema_v5_to_v{database.DATABASE_VERSION}_*.db"))
            self.assertEqual(len(backups), 1)
            conn = sqlite3.connect(backups[0])
            try:
                self.assertEqual(conn.execute("PRAGMA user_version").fetchone()[0], 5)
            finally:
                conn.close()
            self.assertTrue(before)


if __name__ == "__main__":
    unittest.main()
