import unittest
from datetime import date
import core
from tests.test_database import sample_data


class AcceptanceSplitTests(unittest.TestCase):
    def test_invoice_and_acceptance_follow_serial(self):
        data = sample_data()
        data["付款条件"][0].update(款类="验收款", 账期天数=60, 触发条件="开票后", 说明="")
        device = data["设备台账"][0]
        data["设备台账"].append(dict(device, 记录ID="d2", 製造番号="26BS001-002", 機番="A2"))
        device["质保开始日"] = "2026-09-24"
        data["开票记录"] = [dict(device, 款类="验收款", 记录ID="i1", 状态="已开", 含税金额=113,
                               开票日="2026-11-18", 覆盖批次="1", 覆盖製造番号="26BS001-001")]
        rows = core.unpaid_report_rows(data, as_of=date(2026, 12, 15))
        self.assertEqual(len(rows), 2)
        billed, pending = sorted(rows, key=lambda r: r["覆盖製造番号"])
        self.assertEqual(billed["预定回收日期"], "2027/01/17")
        self.assertEqual(billed["预警等级"], "③未到期")
        self.assertEqual(pending["开票日期"], "")
        self.assertIn("未验收", pending["未回收原因"])
        self.assertEqual(sum(r["未回收金额"] for r in rows), 226)
