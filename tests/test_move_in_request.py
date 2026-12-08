import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

import app
import core
import move_in_request


def sample_data(device_count=2):
    data = core.empty_data()
    data["合同订单"] = [{
        "记录ID": "contract-1", "JOB No": "26BS006", "客户": "搬入客户",
        "送货地点": "上海市嘉定区测试路 1 号", "发货地点": "平湖康肯",
    }]
    data["发货批次"] = [
        {"记录ID": "ship-1", "JOB No": "26BS006", "发货批次": "1", "出荷日": "2026-08-28"},
        {"记录ID": "ship-2", "JOB No": "26BS006", "发货批次": "2", "出荷日": "2026-09-01"},
    ]
    data["设备台账"] = [{
        "记录ID": f"dev-{i}", "JOB No": "26BS006", "发货批次": "1",
        "设备型号": "KT1000FI" if i == 0 else "KT1000EPS-C300",
        "機番": f"2580{i}", "製造番号": f"26BS006-{i + 1:02d}",
        "PO No": "PO-1" if i == 0 else "PO-2",
    } for i in range(device_count)]
    return data


class MoveInRequestTests(unittest.TestCase):
    def test_defaults_use_exact_job_and_batch_and_do_not_confuse_ship_date(self):
        data = sample_data()
        defaults = move_in_request.shipment_defaults(data, shipment_id="ship-1")

        self.assertEqual(defaults["batch"], "1")
        self.assertEqual(defaults["address"], "上海市嘉定区测试路 1 号")
        self.assertEqual(defaults["ship_date"], "2026-08-28")
        self.assertEqual(defaults["move_in_date"], "")
        self.assertEqual(len(defaults["devices"]), 2)
        self.assertIn("出荷元", defaults["system_notes"])
        self.assertEqual(defaults["notes"], "")
        self.assertEqual(defaults["devices"][0]["po_no"], "PO-1")

    def test_missing_devices_is_rejected(self):
        data = sample_data()
        data["设备台账"] = []
        with self.assertRaisesRegex(ValueError, "没有关联设备"):
            move_in_request.shipment_defaults(data, shipment_id="ship-1")

    def test_workbook_uses_one_row_per_device_and_preserves_form_details(self):
        form = move_in_request.shipment_defaults(
            sample_data(6), shipment_id="ship-1", issue_date="2026-08-30"
        )
        form.update(move_in_date="2026-08-31", move_in_time="13:00", contact="测试联系人",
                    vehicle_type="ユニック車", vehicle_tonnage="4")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "搬入依頼書.xlsx"
            move_in_request.export_xlsx(form, path)
            workbook = load_workbook(path)
            sheet = workbook["搬入依頼書"]
            self.assertEqual(workbook.sheetnames, ["搬入依頼書"])
            self.assertEqual(sheet.print_area, "'搬入依頼書'!$A$1:$P$35")
            self.assertEqual(sheet.page_setup.orientation, "portrait")
            self.assertFalse(sheet.sheet_properties.pageSetUpPr.fitToPage)
            self.assertEqual(sheet["A1"].value.date().isoformat(), "2026-08-30")
            self.assertEqual(sheet["N11"].value, 6)
            self.assertEqual(sheet["A12"].value, "No.")
            self.assertEqual(sheet["N12"].value, "PO No.")
            for number, device in enumerate(form["devices"], 1):
                row = 12 + number
                self.assertEqual(
                    [sheet[f"{col}{row}"].value for col in "ABCJN"],
                    [number, device["model"], device["machine_no"], device["serial_no"], device["po_no"]],
                )
            self.assertEqual(sheet["C19"].value, "☑ 有り")
            self.assertEqual(sheet["C22"].value, "测试联系人")
            self.assertEqual(sheet["C23"].value.date().isoformat(), "2026-08-31")
            self.assertEqual(sheet["J23"].value, "13:00")
            self.assertEqual(sheet["I24"].value, "t")
            self.assertEqual(sheet["I25"].value, "4 t")
            self.assertEqual(sheet["B28"].value, "特記事項")
            self.assertFalse(sheet.row_breaks.brk)

    def test_workbook_breaks_at_first_page_capacity(self):
        for device_count, page_breaks in ((10, []), (11, [22])):
            with self.subTest(device_count=device_count):
                form = move_in_request.shipment_defaults(
                    sample_data(device_count), shipment_id="ship-1"
                )
                sheet = move_in_request.build_workbook(form).active
                self.assertEqual([br.id for br in sheet.row_breaks.brk], page_breaks)

    def test_workbook_paginates_with_repeated_headers_and_no_lost_devices(self):
        form = move_in_request.shipment_defaults(sample_data(100), shipment_id="ship-1")
        form.update(move_in_date="2026-08-31", notes="现场需要分两次进场")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "搬入依頼書.xlsx"
            move_in_request.export_xlsx(form, path)
            sheet = load_workbook(path).active
            breaks = [br.id for br in sheet.row_breaks.brk]
            self.assertEqual(len(breaks), 3)
            headers = [row for row in range(12, sheet.max_row) if sheet[f"A{row}"].value == "No."]
            self.assertEqual(headers, [12] + [br + 1 for br in breaks])
            self.assertIsNone(sheet.print_title_rows)
            self.assertEqual(
                [(sheet[f"A{row}"].value, sheet[f"C{row}"].value)
                 for row in range(13, sheet.max_row) if sheet[f"N{row}"].value in ("PO-1", "PO-2")],
                [(i + 1, f"2580{i}") for i in range(100)],
            )
            self.assertEqual(
                sum(cell.value == "现场需要分两次进场" for row in sheet.iter_rows() for cell in row),
                1,
            )

    def test_long_special_notes_continue_without_truncation(self):
        data = sample_data(device_count=6)
        form = move_in_request.shipment_defaults(data, shipment_id="ship-1")
        marker = "最后一行特記事項"
        form.update({"move_in_date": "2026-08-31", "notes": "现场要求：" + ("安全确认；" * 45) + marker})

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "搬入依頼書-长特記事項.xlsx"
            move_in_request.export_xlsx(form, path)
            workbook = load_workbook(path, data_only=False)
            sheet = workbook["搬入依頼書"]
            values = "\n".join(
                str(cell.value or "")
                for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row)
                for cell in row
            )
            self.assertIn(marker, values.replace("\n", ""))
            self.assertFalse(any("特記事項（続き）" in str(cell.value or "")
                                 for row in sheet.iter_rows()
                                 for cell in row))

    def test_api_export_reads_current_database_and_writes_installation_folder(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "ledger.db"), operator_name="测试员")
            state = api.load_state()
            data = sample_data()
            api.save_data(data, state["rules"])
            defaults = api.get_move_in_request_defaults("ship-1")
            defaults.update({"move_in_date": "2026-08-31", "contact": "测试联系人"})

            output_dir = root / "搬入依頼書"
            with mock.patch.object(
                app, "_move_in_request_output_dir", return_value=(str(output_dir), "")
            ):
                result = api.export_move_in_request(defaults)

            output = Path(result["path"])
            self.assertTrue(output.is_file())
            self.assertEqual(output.parent, output_dir)
            self.assertEqual(result["device_count"], 2)
            self.assertEqual(load_workbook(output).active["B13"].value, "KT1000FI")

    def test_api_export_rejects_stale_database_revision(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            api = app.Api(str(root / "ledger.db"))
            state = api.load_state()
            api.save_data(sample_data(), state["rules"])
            form = api.get_move_in_request_defaults("ship-1")
            form.update({"move_in_date": "2026-08-31"})
            api.save_data(sample_data(), state["rules"])
            with self.assertRaises(app.database.StaleImportError):
                api.export_move_in_request(form)


if __name__ == "__main__":
    unittest.main()
