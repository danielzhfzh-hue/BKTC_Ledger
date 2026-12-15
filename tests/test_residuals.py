import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path

from openpyxl import load_workbook

import app
import database
import order_ops
import residuals
from tests.test_database import sample_data


def order():
    data = sample_data()
    key = {"JOB No": "26BS001", "款类": "预付款", "覆盖批次": "1"}
    data["开票记录"] = [dict(key, 记录ID="i1", 状态="已开", 开票日="2026-08-02", 含税金额=113.01)]
    data["回款记录"] = [dict(key, 记录ID="p1", 回款日="2026-08-03", 含税金额=112.99)]
    return data


class ResidualTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = str(Path(tmp.name) / "ledger.db")
        database.save_database(self.path, order(), backup=False)
        self.api = app.Api(self.path, operator_name="测试用户")
        self.state = self.api.load_state()
        self.row = self.api.get_erp_workspace()["residuals"][0]

    def request(self, **options):
        payload = dict(job="26BS001", keys=[self.row["key"]], mode="writeoff",
                       confirmed=True, finance_confirmed=True, reason="分批付款尾差")
        payload.update(options)
        return self.api.process_residuals(payload, self.api.database_revision, self.path)

    def test_actual_invoice_not_estimate_and_undo(self):
        self.assertEqual((self.row["contract"], self.row["billed"], self.row["paid"], self.row["cents"]),
                         (11300, 11301, 11299, 2))
        self.assertEqual(self.api.get_erp_workspace()["finance"]["open_amounts"], {"RMB": .02})
        result = self.request(cents=999)
        self.assertTrue(Path(result["backup"]).exists())
        self.assertEqual(database.load_database(self.path), self.state["data"])
        w = self.api.get_erp_workspace()
        self.assertEqual(w["residuals"], [])
        self.assertEqual(w["orders"][0]["writeoff"], .02)
        self.assertEqual(w["orders"][0]["billed_balance"], 0)
        self.assertEqual(w["orders"][0]["paid_amount"], 112.99)
        self.assertEqual(w["orders"][0]["outstanding"], 0)
        self.assertEqual(w["adjustments"][0]["operator"], "测试用户")
        with self.assertRaises(ValueError):
            self.request()
        self.request(mode="undo", id=w["adjustments"][0]["id"], note="误选")
        w = self.api.get_erp_workspace()
        self.assertEqual(w["residuals"][0]["cents"], 2)
        self.assertEqual(w["adjustments"][0]["closed"], "已撤销")
        self.assertTrue(database.verify_audit_chain(self.path)["ok"])
        events = database.get_audit_events(self.path, {"table_name": "尾差处理", "job_no": "26BS001"})
        self.assertEqual(events["total_matched"], 2)

    def test_atomic_validation(self):
        for options in ({"confirmed": False}, {"finance_confirmed": False}, {"job": "other"},
                        {"reason": "其他"}, {"keys": [self.row["key"], "stale"]},
                        {"keys": [self.row["key"]] * 2}, {"mode": "carry", "review": "2001-01-01"}):
            with self.subTest(options=options), self.assertRaises(ValueError):
                self.request(**options)
        self.assertEqual(database.get_revision(self.path), self.state["database_info"]["revision"])
        self.assertNotIn(residuals.HISTORY, database.get_rules(self.path))

    def test_stale_window_rejected(self):
        database.save_database(self.path, order())
        with self.assertRaises(database.StaleImportError):
            self.request()

    def test_repayment_invalidates_once_even_if_payment_reverted(self):
        self.request()
        data = order()
        data["回款记录"][0]["含税金额"] = 113.01
        self.api.save_data(data, self.state["rules"])
        w = self.api.get_erp_workspace()
        self.assertEqual(w["adjustments"][0]["closed"], "自动失效")
        self.assertEqual(w["orders"][0]["writeoff"], 0)
        self.assertEqual(w["orders"][0]["billed_balance"], 0)
        self.assertEqual(w["residuals"], [])
        self.api.save_data(order(), {residuals.HISTORY: [{"fake": True}]})
        self.assertEqual(self.api.get_erp_workspace()["residuals"][0]["cents"], 2)
        self.assertTrue(database.verify_audit_chain(self.path)["ok"])

    def test_defer_and_carry_do_not_write_off(self):
        tomorrow = (date.today() + timedelta(days=1)).isoformat()
        for mode in ("carry", "defer"):
            result = self.request(mode=mode, review=tomorrow, finance_confirmed=False)
            w = self.api.get_erp_workspace()
            self.assertFalse(w["residuals"])
            self.assertEqual(w["orders"][0]["outstanding"], .02)
            self.assertEqual(w["orders"][0]["writeoff"], 0)
            due = order_ops.build_workspace(order(), result["rules"], today=tomorrow)
            self.assertEqual(due["residuals"][0]["status"], "到期复核")
            self.request(mode="undo", id=w["adjustments"][-1]["id"], note="重选")

    def test_foreign_currency_and_limit_checks(self):
        data = order()
        data["合同订单"][0]["币种"] = "USD"
        self.api.save_data(data)
        self.assertFalse(any(r.get("key") for r in self.api.get_erp_workspace()["residuals"]))
        for values in ([100, 1, 5], [100, 2, 1]):
            self.api.save_data(data, {residuals.LIMITS: {"USD": values}})
            self.row = self.api.get_erp_workspace()["residuals"][0]
            with self.assertRaisesRegex(ValueError, "上限"):
                self.request()

    def test_preserve_unbilled_balance_when_invoice_is_partial(self):
        data = order()
        data["开票记录"][0]["含税金额"] = 100
        data["回款记录"][0]["含税金额"] = 99.99
        w = order_ops.build_workspace(data)
        self.assertEqual(w["orders"][0]["outstanding"], 13.01)
        self.assertFalse(w["residuals"])

    def test_export_protects_journal_and_has_no_circular_sum(self):
        self.request(note="=1+2")
        result = self.api.generate(self.state["data"], self.state["rules"])
        book = load_workbook(result["out"])
        self.addCleanup(book.close)
        self.assertEqual(book["导航页"]["N3"].value, .02)
        self.assertEqual(book["尾差处理记录"]["I2"].value, .02)
        self.assertEqual(book["尾差处理记录"]["M2"].data_type, "s")
        self.assertEqual(book["未回收管理表"]["H3"].value, "=0")
        self.assertEqual(result["counts"]["未回收行数"], 0)
        self.assertTrue(database.verify_audit_chain(self.path)["ok"])


    def test_two_batches_share_the_order_limit(self):
        data = order()
        for table in ("发货批次", "设备台账", "开票记录", "回款记录"):
            new = dict(data[table][0])
            new["记录ID"] += "_2"
            if table == "设备台账":
                new["製造番号"] = "SN002"
            new["发货批次" if table in ("发货批次", "设备台账") else "覆盖批次"] = "2"
            data[table].append(new)
        self.api.save_data(data, {residuals.LIMITS: {"RMB": [10, 5, 3]}})
        keys = [r["key"] for r in self.api.get_erp_workspace()["residuals"]]
        self.assertEqual(len(keys), 2)
        with self.assertRaisesRegex(ValueError, "上限"):
            self.request(keys=keys)
        self.assertFalse(self.api.get_erp_workspace()["adjustments"])
        self.request(keys=keys[:1])
        with self.assertRaisesRegex(ValueError, "上限"):
            self.request(keys=keys[1:])
        self.assertEqual(self.api.get_erp_workspace()["orders"][0]["writeoff"], .02)

    def test_partial_payment_requires_new_confirmation(self):
        self.request()
        data = order()
        data["回款记录"].append({**data["回款记录"][0], "记录ID": "p2", "含税金额": .01})
        self.api.save_data(data)
        w = self.api.get_erp_workspace()
        self.assertEqual(w["orders"][0]["writeoff"], 0)
        self.assertEqual(w["residuals"][0]["cents"], 1)
        self.assertEqual(w["orders"][0]["outstanding"], .01)
        self.assertEqual(w["adjustments"][0]["closed"], "自动失效")

    def test_lower_limits_do_not_undo_prior_decisions(self):
        self.request()
        self.api.save_data(order(), {residuals.LIMITS: {"RMB": [0, 0, 0]}})
        self.assertEqual(self.api.get_erp_workspace()["orders"][0]["writeoff"], .02)
        with self.assertRaisesRegex(ValueError, "限额"):
            self.api.save_data(order(), {residuals.LIMITS: {"RMB": [10, 50, 100]}})

    def test_editable_import_invalidates_writeoff(self):
        self.request()
        book = Path(self.path).with_name('editable.xlsx')
        database.export_editable_workbook(self.path, book)
        wb = load_workbook(book)
        ws = wb["回款记录"]
        headers = {cell.value: cell.column for cell in ws[1]}
        ws.cell(2, headers["含税金额"]).value = 113.01
        wb.save(book)
        wb.close()
        preview = self.api.preview_editable_import(str(book))
        result = self.api.confirm_editable_import(preview["token"], True)
        self.assertEqual(result['rules'][residuals.HISTORY][0]['closed'], '自动失效')
        self.assertTrue(database.verify_audit_chain(self.path)['ok'])
        self.assertEqual(self.api.get_erp_workspace()['orders'][0]['billed_balance'], 0)
