import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

import core
import database
from tests.test_database import sample_data


class JobNumberTests(unittest.TestCase):
    def test_free_form_identifiers_survive_save_export_and_reimport(self):
        jobs = ["A/b-001.02", "A:b-001.02", "x'Y", '=?[]*"\\!#|', "0001", "0", "abc",
                "ABC", "+only", "'=x", "__proto__", "导航页", "未回收管理表", "A" * 60, "26BS001"]
        data = core.empty_data()
        for i, job in enumerate(jobs):
            for table, rows in sample_data().items():
                for row in rows:
                    row["记录ID"] += str(i)
                    row["JOB No"] = job
                    data[table].append(row)
        with tempfile.TemporaryDirectory() as tmp:
            db, edit, report = [Path(tmp) / n for n in ("test.db", "edit.xlsx", "report.xlsx")]
            database.save_database(db, data, backup=False)
            saved = database.load_database(db)
            database.export_editable_workbook(db, edit)
            restored = database.prepare_editable_import(db, edit)
            self.assertFalse(restored.changes)
            for table in ("合同订单", "设备台账", "发货批次", "付款条件"):
                self.assertCountEqual([r["JOB No"] for r in restored.data[table]], jobs)
            core.generate_xlsx(saved, report)
            book = load_workbook(report)
            sheets = {sheet["D3"].value: sheet for sheet in book.worksheets[2:]}
            self.assertCountEqual(sheets, jobs)
            for i, job in enumerate(sorted(jobs), 3):
                sheet = sheets[job]
                self.assertEqual(sheet["D3"].data_type, "s")
                self.assertLessEqual(len(sheet.title), 31)
                ref = "'" + sheet.title.replace("'", "''") + "'!"
                self.assertIn(ref, book["导航页"][f"B{i}"].value)
                self.assertIn(ref, book["导航页"][f"H{i}"].value)
                self.assertIn(ref, book["未回收管理表"][f"B{i}"].value)

    def test_blank_and_duplicate_ids(self):
        for job in ("", "  ", "A\nB", "26BS001"):
            data = sample_data()
            data["合同订单"].append({"JOB No": job, "客户": "测试"})
            issues = core.validate(core.derive(data))
            self.assertTrue(any(i["severity"] == "error" and "JOB No" in i["msg"] for i in issues))
