#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate the Japanese 装置搬入依頼書 used by the shipment workflow.

The KE-403 sheet uses the original A:Q grid and section labels, with
one line for each device. Additional devices and notes can continue on
later A4 pages.
"""

from __future__ import annotations

import os
import re
import tempfile
from datetime import date, datetime
from io import BytesIO
from itertools import groupby
from unicodedata import normalize

from openpyxl import Workbook
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, XDRPositiveSize2D
from openpyxl.utils.cell import get_column_letter
from openpyxl.utils.units import inch_to_EMU
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break
from PIL import Image as RasterImage, ImageDraw


THIN = Side(style="thin", color="000000")
DOUBLE = Side(style="double", color="000000")
GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
LABEL_FILL = PatternFill("solid", fgColor="E0E0E0")
FONT = Font(name="宋体", size=12, color="000000")
DATA_FONT = Font(name="宋体", size=14, color="000000")
SMALL_FONT = Font(name="宋体", size=11, color="000000")
TOP_FONT = Font(name="ＭＳ Ｐ明朝", size=12, color="000000")
TITLE_FONT = Font(name="ＭＳ Ｐ明朝", size=18, color="000000", underline="double")
DEPARTMENT_FONT = Font(name="ＭＳ Ｐ明朝", size=12, color="000000", underline="single")
CENTER = Alignment(horizontal="center", vertical="center")
WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FORM_LAST_COL = 17
COLUMN_WIDTHS = (5.44, 22.81, 4.08, 7.9, 2.81, 4.08, 4.35, 3.17, 3.99,
                 3.08, 4.99, 2.9, 1.9, 6.99, 16.62, 9.35, 9.35)
TOP_ROW_HEIGHTS = (20.25, 20.25, 20.25, 13.5, 25.5, 14.25, 20.25, 20.25, 20.25, 9)
DEVICE_HEADER_ROW = 11
DEVICE_COLUMNS = (
    (2, 2, "機　　　種", "model"),
    (3, 11, "機　　　番", "machine_no"),
    (12, 17, "制      番", "serial_no"),
)
DETAIL_ROW_HEIGHTS = (43, 38.25, 18, 30.75, 56.25, 32.25, 32.25, 24.75, 24.75, 24.75, 24.75)
NOTE_ROW_HEIGHTS = (21, 21, 21, 21, 16, 21, 21, 21)
NOTE_LINE_WIDTH = 38
PRINT_SCALE = 80
# With the original margins, 80% leaves approximately 960 unscaled points per A4 page.
PAGE_CONTENT_HEIGHT = 930


def _text(value):
    raw = "" if value is None else str(value)
    return "'" + raw if raw.startswith(("=", "+", "-", "@")) else raw


def _date_value(value):
    if isinstance(value, (datetime, date)):
        return value.date() if isinstance(value, datetime) else value
    try:
        return date.fromisoformat(str(value))
    except (TypeError, ValueError):
        return _text(value)


def _set(ws, cell, value="", *, font=None, alignment=None, border=None,
         fill=None, number_format=None):
    target = ws[cell]
    target.value = _date_value(value) if number_format == "date" else (
        _text(value) if isinstance(value, str) else value
    )
    target.font = font or FONT
    target.alignment = alignment or Alignment(vertical="center")
    if border:
        target.border = border
    if fill:
        target.fill = fill
    if number_format == "date":
        target.number_format = "[$-804]yyyy\\年m\\月d\\日"
    elif number_format:
        target.number_format = number_format
    return target


def _merge(ws, start_row, start_col, end_row, end_col, value="", **style):
    anchor = f"{get_column_letter(start_col)}{start_row}"
    cell = _set(ws, anchor, value, **style)
    if (start_row, start_col) != (end_row, end_col):
        ws.merge_cells(start_row=start_row, start_column=start_col,
                       end_row=end_row, end_column=end_col)
    if style.get("fill"):
        for row in ws.iter_rows(min_row=start_row, max_row=end_row,
                                min_col=start_col, max_col=end_col):
            for member in row:
                member.fill = style["fill"]
    return cell


def _field_label(ws, row, number, label, end_row=None):
    end_row = end_row or row
    _merge(ws, row, 1, end_row, 1, number, fill=LABEL_FILL, alignment=CENTER,
           border=Border(left=THIN, right=DOUBLE, top=THIN, bottom=THIN))
    _merge(ws, row, 2, end_row, 2, label, fill=LABEL_FILL, alignment=CENTER,
           border=Border(left=DOUBLE, right=THIN, top=THIN, bottom=THIN))


def shipment_defaults(data, shipment_id=None, job_no=None, batch=None,
                      issue_date=None):
    """Build form defaults from an authoritative database-shaped data object."""
    shipments = data.get("发货批次", [])
    shipment = None
    if shipment_id:
        shipment = next((r for r in shipments
                         if str(r.get("记录ID", "")) == str(shipment_id)), None)
    if shipment is None and job_no is not None and batch is not None:
        shipment = next((r for r in shipments
                         if str(r.get("JOB No", "")) == str(job_no)
                         and str(r.get("发货批次", "")) == str(batch)), None)
    if shipment is None:
        raise ValueError("找不到所选发货批次，请刷新数据后重试")

    job = str(shipment.get("JOB No") or "")
    batch_name = str(shipment.get("发货批次") or "")
    devices = [r for r in data.get("设备台账", [])
               if str(r.get("JOB No") or "") == job
               and str(r.get("发货批次") or "") == batch_name]
    if not devices:
        raise ValueError(f"批次 {job} / {batch_name} 没有关联设备，无法生成搬入依頼書")
    contract = next((r for r in data.get("合同订单", [])
                     if str(r.get("JOB No") or "") == job), {})
    customer = str(contract.get("客户") or "")
    address = str(contract.get("送货地点") or "")
    ship_from = str(contract.get("发货地点") or "")
    models = sorted({str(r.get("设备型号") or "") for r in devices if r.get("设备型号")})
    machine_numbers = [str(r.get("機番") or "") for r in devices]
    note_lines = []
    if ship_from:
        note_lines.append(f"※出荷元：{ship_from}")
    if shipment.get("出荷日"):
        note_lines.append(f"※出荷日：{shipment.get('出荷日')}")
    return {
        "shipment_id": str(shipment.get("记录ID") or ""),
        "job_no": job,
        "batch": batch_name,
        "customer": customer,
        "address": address,
        "ship_from": ship_from,
        "ship_date": str(shipment.get("出荷日") or ""),
        "devices": [
            {"model": str(r.get("设备型号") or ""),
             "machine_no": str(r.get("機番") or ""),
             "serial_no": str(r.get("製造番号") or ""),
             "po_no": str(r.get("PO No") or "")}
            for r in devices
        ],
        "models": models,
        "has_customer_id": all(machine_numbers),
        "issue_date": str(issue_date or date.today().isoformat()),
        "move_in_date": "",
        "move_in_time": "",
        "move_in_period": "",
        "contact": "",
        "vehicle_type": "",
        "vehicle_tonnage": "",
        "vehicle_note": "",
        "department": "本社工場　/　物流購買部　/　技術設計部　/　技術サービス部",
        "other_department": "平湖康肯",
        "system_notes": "\n".join(note_lines),
        "notes": "",
        "manager": "",
        "issuer": "",
    }


def _wrap_note_lines(values, width=NOTE_LINE_WIDTH):
    """Wrap note lines to a conservative width for the merged A4 note cells."""
    lines = []
    for value in values:
        text = "" if value is None else str(value)
        if not text:
            lines.append("")
            continue
        while len(text) > width:
            lines.append(text[:width])
            text = text[width:]
        lines.append(text)
    return lines


def _write_device_header(ws, row):
    ws.row_dimensions[row].height = 19.5
    _merge(ws, row, 1, row, 1, fill=LABEL_FILL,
           border=Border(left=THIN, top=THIN, bottom=DOUBLE))
    _merge(ws, row, 2, row, 2, "項　　　目", fill=LABEL_FILL, alignment=CENTER,
           border=Border(left=DOUBLE, right=THIN, top=THIN, bottom=DOUBLE))
    _merge(ws, row, 3, row, FORM_LAST_COL, "内　　　容", alignment=CENTER, border=GRID)
    row += 1
    ws.row_dimensions[row].height = 15.75
    _merge(ws, row, 1, row, 1, 1, fill=LABEL_FILL, alignment=CENTER,
           border=Border(left=THIN, top=DOUBLE, bottom=THIN))
    for start, end, label, _ in DEVICE_COLUMNS:
        _merge(ws, row, start, row, end, label, alignment=CENTER, fill=LABEL_FILL,
               border=Border(left=DOUBLE, right=THIN, top=DOUBLE, bottom=THIN))
    return row


def _device_height(index):
    return 46 if index == 0 else 54


def _write_device_table(ws, devices, page_height):
    """Repeat the original headings on equipment continuation pages."""
    row = DEVICE_HEADER_ROW
    written = 0
    details_height = sum(DETAIL_ROW_HEIGHTS) + sum(NOTE_ROW_HEIGHTS)
    while True:
        row = _write_device_header(ws, row)
        page_height += 19.5 + 15.75
        remaining = len(devices) - written
        equipment_height = sum(_device_height(i) for i in range(written, len(devices)))
        count = remaining
        if remaining > 1 and page_height + equipment_height + details_height > PAGE_CONTENT_HEIGHT:
            count = 0
            while count < remaining - 1:
                height = _device_height(written + count)
                if page_height + height > PAGE_CONTENT_HEIGHT:
                    break
                count += 1
                page_height += height
        else:
            page_height += equipment_height

        if count:
            _merge(ws, row + 1, 1, row + count, 1, 2, fill=LABEL_FILL, alignment=CENTER,
                   border=Border(left=THIN, top=THIN, bottom=THIN))
        for index in range(written, written + count):
            row += 1
            ws.row_dimensions[row].height = _device_height(index)
            device = devices[index]
            for start, end, _, field in DEVICE_COLUMNS:
                _merge(ws, row, start, row, end, device.get(field, ""), border=GRID,
                       alignment=Alignment(horizontal="center", vertical="center", shrink_to_fit=True),
                       number_format="@")
        written += count
        if written == len(devices):
            return row, page_height
        ws.row_breaks.append(Break(id=row))
        row += 1
        page_height = 0


def _time_periods(form):
    selected = str(form.get("move_in_period") or "").strip().upper()
    if selected in ("AM", "PM"):
        return {selected}
    text = normalize("NFKC", str(form.get("move_in_time") or "")).upper()
    explicit = set(re.findall(r"(?<![A-Z])(?:AM|PM)(?![A-Z])", text))
    if explicit:
        return explicit
    hours = re.findall(r"(?<!\d)([01]?\d|2[0-3]):[0-5]\d(?!\d)", text)
    return {"AM" if int(hour) < 12 else "PM" for hour in hours}


def _circle_period(ws, row, col, left):
    """Place the original-style oval around a period in the merged C:F cell."""
    ellipse = RasterImage.new("RGBA", (228, 132))
    ImageDraw.Draw(ellipse).ellipse((4, 4, 223, 127), outline="black", width=4)
    drawing = BytesIO()
    ellipse.save(drawing, format="PNG")
    drawing.seek(0)
    image = Image(drawing)
    image.anchor = OneCellAnchor(
        _from=AnchorMarker(col=col - 1, row=row - 1, colOff=inch_to_EMU(left / 72),
                           rowOff=inch_to_EMU(5.5 / 72)),
        ext=XDRPositiveSize2D(cx=inch_to_EMU(38 / 72), cy=inch_to_EMU(22 / 72)),
    )
    ws.add_image(image)


def _write_request_details(ws, row, form):
    for offset, height in enumerate(DETAIL_ROW_HEIGHTS):
        ws.row_dimensions[row + offset].height = height

    _field_label(ws, row, 3, "客先装置ID No.")
    has_id = form.get("has_customer_id")
    _merge(ws, row, 3, row, 4, "☑ 有り" if has_id else "☐ 有り",
           font=DATA_FONT, border=GRID, alignment=CENTER)
    _merge(ws, row, 5, row, 15, border=GRID)
    _merge(ws, row, 16, row, 17, "☐ 無し" if has_id else "☑ 無し",
           font=DATA_FONT, border=GRID, alignment=CENTER)

    for number, label, field, height in (
        (4, "搬入先名", "customer", 1),
        (5, "搬入先住所", "address", 2),
        (6, "搬入連絡先", "contact", 1),
    ):
        row += 1
        end_row = row + height - 1
        _field_label(ws, row, number, label, end_row)
        _merge(ws, row, 3, end_row, FORM_LAST_COL, form.get(field, ""),
               font=DATA_FONT, border=GRID, alignment=WRAP)
        row = end_row

    row += 1
    _field_label(ws, row, 7, "搬入日時", row + 1)
    _merge(ws, row, 3, row, 8, form.get("move_in_date", ""), font=DATA_FONT,
           border=Border(top=THIN, left=THIN), alignment=CENTER, number_format="date")
    _merge(ws, row, 9, row, 10, border=Border(top=THIN))
    _merge(ws, row, 11, row, 14, form.get("move_in_time", ""), font=DATA_FONT,
           border=Border(top=THIN), alignment=Alignment(vertical="center", shrink_to_fit=True))
    _set(ws, f"O{row}", border=Border(top=THIN))
    _merge(ws, row, 16, row, 17, border=Border(top=THIN, right=THIN))

    row += 1
    _merge(ws, row, 3, row, 6, "AM　・　PM", font=DATA_FONT, alignment=CENTER,
           border=Border(bottom=THIN, left=THIN))
    periods = _time_periods(form)
    for period, col, left in (("AM", 3, 5), ("PM", 4, 39)):
        if period in periods:
            _circle_period(ws, row, col, left)
    for col, value in (("G", ""), ("H", "："), ("I", "")):
        _set(ws, f"{col}{row}", value, font=DATA_FONT, alignment=CENTER,
             border=Border(bottom=THIN))
    _merge(ws, row, 10, row, FORM_LAST_COL, border=Border(bottom=THIN, right=THIN))

    row += 1
    _field_label(ws, row, 8, "搬入車両", row + 3)
    chosen = form.get("vehicle_type")
    for offset, label in enumerate(("平ボディー", "ユニック車", "パワーゲート車", "その他")):
        line = row + offset
        top = THIN if offset == 0 else None
        bottom = THIN if offset == 3 else None
        body = Border(top=top, bottom=bottom)
        _set(ws, f"C{line}", "☑" if chosen == label else "☐", alignment=CENTER,
             border=Border(top=top, bottom=bottom, left=THIN))
        _merge(ws, line, 4, line, 7, label, alignment=WRAP, border=body)
        tonnage = form.get("vehicle_tonnage") if chosen == label else ""
        _merge(ws, line, 8, line, 9, "※１" if offset == 3 else str(tonnage or "").strip(),
               alignment=CENTER, border=body)
        _set(ws, f"J{line}", "t" if offset < 3 else "", border=body)
        note = form.get("vehicle_note", "") if offset == 3 else ""
        _merge(ws, line, 11, line, FORM_LAST_COL, note, font=SMALL_FONT,
               alignment=Alignment(vertical="center", shrink_to_fit=True),
               border=Border(top=top, bottom=bottom, right=THIN))
    return row + 4


def _po_notes(devices):
    groups = {}
    for index, device in enumerate(devices, 1):
        po = str(device.get("po_no") or "").strip()
        if po:
            groups.setdefault(po, []).append(index)
    if len(groups) == 1:
        po, positions = next(iter(groups.items()))
        if len(positions) == len(devices):
            return [f"PO:{po}"]
    notes = []
    for po, positions in groups.items():
        ranges = []
        for _, adjacent in groupby(enumerate(positions), lambda item: item[1] - item[0]):
            run = [position for _, position in adjacent]
            ranges.append(str(run[0]) if len(run) == 1 else f"{run[0]}～{run[-1]}")
        notes.append(f"PO:{po}（設備順 {'、'.join(ranges)}）")
    return notes


def _write_notes(ws, row, form, devices, page_height):
    system_notes = str(form.get("system_notes") or "").splitlines()
    if not system_notes:
        if form.get("ship_from"):
            system_notes.append(f"※出荷元：{form['ship_from']}")
        if form.get("ship_date"):
            system_notes.append(f"※出荷日：{form['ship_date']}")
    notes = _wrap_note_lines(system_notes + str(form.get("notes") or "").splitlines()
                             + _po_notes(devices))
    count = max(len(NOTE_ROW_HEIGHTS), len(notes))
    written = 0
    while written < count:
        heights = []
        while written + len(heights) < count:
            index = written + len(heights)
            height = NOTE_ROW_HEIGHTS[index] if index < len(NOTE_ROW_HEIGHTS) else 21
            if page_height + height > PAGE_CONTENT_HEIGHT:
                break
            heights.append(height)
            page_height += height
        if heights:
            _field_label(ws, row, 9, "特記事項", row + len(heights) - 1)
        for offset, height in enumerate(heights):
            ws.row_dimensions[row].height = height
            value = notes[written] if written < len(notes) else ""
            border = Border(left=THIN, right=THIN, top=THIN if offset == 0 else None,
                            bottom=THIN if offset == len(heights) - 1 else None)
            _merge(ws, row, 3, row, FORM_LAST_COL, value, alignment=WRAP, border=border)
            row += 1
            written += 1
        if written < count:
            ws.row_breaks.append(Break(id=row - 1))
            page_height = 0
    return row - 1


def build_workbook(form):
    """Build the KE-403 form in the supplied template's original grid."""
    wb = Workbook()
    ws = wb.active
    ws.title = "搬入依頼書"
    ws.sheet_view.showGridLines = False
    for col, width in enumerate(COLUMN_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.sheet_format.defaultRowHeight = 13
    for row, height in enumerate(TOP_ROW_HEIGHTS, 1):
        ws.row_dimensions[row].height = height

    _merge(ws, 1, 1, 1, 2, form.get("issue_date", ""), alignment=CENTER, number_format="date")
    _merge(ws, 1, 14, 1, FORM_LAST_COL, "[KE-403]", font=TOP_FONT,
           alignment=Alignment(horizontal="right", vertical="center"))
    _merge(ws, 2, 1, 2, FORM_LAST_COL, form.get("department", ""), font=DEPARTMENT_FONT)
    other = form.get("other_department") or ""
    _merge(ws, 3, 1, 3, FORM_LAST_COL, f"他（　　　{other}　　　）", font=DEPARTMENT_FONT)
    _merge(ws, 5, 1, 5, FORM_LAST_COL, "装 置 搬 入 依 頼 書", font=TITLE_FONT, alignment=CENTER)
    for col, label, key in ((16, "所属長", "manager"), (17, "発行者", "issuer")):
        _set(ws, f"{get_column_letter(col)}6", label, font=TOP_FONT, alignment=CENTER, border=GRID)
        _merge(ws, 7, col, 9, col, form.get(key, ""), font=TOP_FONT, border=GRID,
               alignment=Alignment(horizontal="center", vertical="center", shrink_to_fit=True))

    devices = form.get("devices") or []
    device_end, page_height = _write_device_table(ws, devices, sum(TOP_ROW_HEIGHTS))
    note_start = _write_request_details(ws, device_end + 1, form)
    last_row = _write_notes(ws, note_start, form, devices, page_height + sum(DETAIL_ROW_HEIGHTS))

    ws.print_area = f"A1:Q{last_row}"
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    # Keep the full width on A4 while allowing manual row breaks.
    ws.page_setup.scale = PRINT_SCALE
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_margins = PageMargins(left=0.75, right=0.22, top=0.82, bottom=0.2,
                                  header=0.54, footer=0.2)
    ws.sheet_properties.pageSetUpPr.autoPageBreaks = True
    ws.freeze_panes = "A13"
    wb.properties.title = f"搬入依頼書 {form.get('job_no', '')} {form.get('batch', '')}"
    wb.properties.creator = "上海康肯销售订单管理系统"
    return wb


def validate_form(form):
    errors = []
    if not str(form.get("job_no") or "").strip():
        errors.append("缺少 JOB No")
    if not str(form.get("batch") or "").strip():
        errors.append("缺少发货批次")
    if not form.get("devices"):
        errors.append("批次至少需要一台设备")
    if not str(form.get("customer") or "").strip():
        errors.append("搬入先名不能为空")
    if not str(form.get("address") or "").strip():
        errors.append("搬入先地址不能为空")
    if not str(form.get("move_in_date") or "").strip():
        errors.append("搬入日期不能为空")
    return errors


def export_xlsx(form, path):
    errors = validate_form(form)
    if errors:
        raise ValueError("；".join(errors))
    path = os.path.abspath(os.fspath(path))
    os.makedirs(os.path.dirname(path), exist_ok=True)
    workbook = build_workbook(form)
    fd, temporary = tempfile.mkstemp(prefix=".move-in-", suffix=".xlsx",
                                      dir=os.path.dirname(path))
    os.close(fd)
    try:
        workbook.save(temporary)
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)
    return path
