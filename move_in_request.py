#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate the Japanese 装置搬入依頼書 used by the shipment workflow.

The A4 workbook follows the supplied KE-403 form, with one line per
device and an additional PO field. Continuation pages repeat the device
headings and keep the numbering continuous.
"""

from __future__ import annotations

import os
import tempfile
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break


THIN = Side(style="thin", color="000000")
GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
LABEL_FILL = PatternFill("solid", fgColor="E0E0E0")
FONT = Font(name="ＭＳ Ｐ明朝", size=12, color="000000")
SMALL_FONT = Font(name="ＭＳ Ｐ明朝", size=10, color="000000")
TITLE_FONT = Font(name="ＭＳ Ｐ明朝", size=18, color="000000", bold=True, underline="single")
DEPARTMENT_FONT = Font(name="ＭＳ Ｐ明朝", size=12, color="000000", underline="single")
DETAIL_FONT = Font(name="ＭＳ Ｐ明朝", size=10, color="000000")

NOTE_LINE_WIDTH = 32
FORM_LAST_COL = 16
DEVICE_HEADER_ROW = 12
DEVICE_HEADER_HEIGHT = 20
DEVICE_ROW_HEIGHT = 23
DEFAULT_ROW_HEIGHT = 20
NOTE_ROW_HEIGHT = 21
MIN_NOTE_ROWS = 8
PRINT_SCALE = 90
# A4 at 90% with quarter-inch top and bottom margins has about 895 pt
# available before scaling. Leave room for printer and font differences.
PAGE_CONTENT_HEIGHT = 850
DETAIL_ROW_HEIGHTS = (20, 20, 32, 28, 26, 21, 21, 21, 21)
DEVICE_COLUMNS = (
    (1, 1, "No.", None),
    (2, 2, "機　　　種", "model"),
    (3, 9, "機　　　番", "machine_no"),
    (10, 13, "制　　　番", "serial_no"),
    (14, 16, "PO No.", "po_no"),
)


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
    ws.merge_cells(start_row=start_row, start_column=start_col,
                   end_row=end_row, end_column=end_col)
    border = style.get("border")
    fill = style.get("fill")
    for row in ws.iter_rows(min_row=start_row, max_row=end_row,
                            min_col=start_col, max_col=end_col):
        for cell in row:
            if border:
                cell.border = border
            if fill:
                cell.fill = fill
            cell.font = style.get("font") or FONT
            cell.alignment = style.get("alignment") or Alignment(vertical="center")
    return _set(ws, f"{chr(64 + start_col)}{start_row}", value, **style)


def _row_style(ws, row, start=1, end=17, *, height=21, border=GRID,
               fill=None, font=None):
    ws.row_dimensions[row].height = height
    for col in range(start, end + 1):
        cell = ws.cell(row, col)
        cell.font = font or FONT
        cell.alignment = Alignment(vertical="center")
        if border:
            cell.border = border
        if fill:
            cell.fill = fill


def _field_label(ws, row, number, label, end_row=None):
    end_row = end_row or row
    _merge(ws, row, 1, end_row, 1, number, font=FONT, fill=LABEL_FILL,
           border=GRID, alignment=Alignment(horizontal="center", vertical="center"))
    _merge(ws, row, 2, end_row, 2, label, font=FONT, fill=LABEL_FILL,
           border=GRID, alignment=Alignment(horizontal="center", vertical="center"))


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


def _write_device_row(ws, row, number=None, device=None):
    header = device is None
    ws.row_dimensions[row].height = DEVICE_HEADER_HEIGHT if header else DEVICE_ROW_HEIGHT
    center = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
    for start, end, label, key in DEVICE_COLUMNS:
        value = label if header else number if key is None else device.get(key, "")
        _merge(ws, row, start, row, end, value, font=DETAIL_FONT, border=GRID,
               fill=LABEL_FILL if header or key is None else None, alignment=center)


def _write_device_table(ws, devices):
    """Keep at least one device with the request details on the last device page."""
    row = DEVICE_HEADER_ROW
    page_height = sum(ws.row_dimensions[r].height for r in range(1, row))
    details_height = sum(DETAIL_ROW_HEIGHTS) + MIN_NOTE_ROWS * NOTE_ROW_HEIGHT
    written = 0
    while True:
        _write_device_row(ws, row)
        room = PAGE_CONTENT_HEIGHT - page_height - DEVICE_HEADER_HEIGHT
        remaining = len(devices) - written
        count = remaining
        if remaining > 1 and remaining * DEVICE_ROW_HEIGHT + details_height > room:
            count = min(remaining - 1, int(room // DEVICE_ROW_HEIGHT))
        for device in devices[written:written + count]:
            written += 1
            row += 1
            _write_device_row(ws, row, written, device)
        if written == len(devices):
            return row
        ws.row_breaks.append(Break(id=row))
        row += 1
        page_height = 0


def build_workbook(form):
    """Build the normalized KE-403-style workbook from a validated form."""
    wb = Workbook()
    ws = wb.active
    ws.title = "搬入依頼書"
    ws.sheet_view.showGridLines = False
    widths = {"A": 6, "B": 22, "C": 5, "D": 5, "E": 5, "F": 5,
              "G": 5, "H": 4, "I": 4, "J": 6, "K": 6, "L": 6,
              "M": 6, "N": 6, "O": 8, "P": 8}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.sheet_format.defaultRowHeight = DEFAULT_ROW_HEIGHT
    for row, height in {1: 20.25, 2: 20.25, 3: 20.25, 4: 13.5, 5: 25.5,
                        6: 14.25, 7: 20.25, 8: 20.25, 9: 20.25,
                        10: 9, 11: 19.5}.items():
        ws.row_dimensions[row].height = height

    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)

    _merge(ws, 1, 1, 1, 2, form.get("issue_date", ""), font=FONT,
           alignment=left, number_format="date")
    _merge(ws, 1, 13, 1, FORM_LAST_COL, "[KE-403]", font=SMALL_FONT,
           alignment=right_align())
    _merge(ws, 2, 1, 2, FORM_LAST_COL, form.get("department", ""),
           font=DEPARTMENT_FONT, alignment=left)
    other = form.get("other_department", "")
    _merge(ws, 3, 1, 3, FORM_LAST_COL,
           f"他（　　　{other}　　　）" if other else "他（　　　　　　　　　）",
           font=DEPARTMENT_FONT, alignment=left)
    _merge(ws, 5, 1, 5, FORM_LAST_COL, "装 置 搬 入 依 頼 書",
           font=TITLE_FONT, alignment=center)
    for col, label, value in ((15, "所属長", form.get("manager", "")),
                              (16, "発行者", form.get("issuer", ""))):
        _set(ws, f"{chr(64 + col)}6", label, font=SMALL_FONT, border=GRID, alignment=center)
        _merge(ws, 7, col, 9, col, value, font=FONT, border=GRID,
               alignment=Alignment(horizontal="center", vertical="center", shrink_to_fit=True))

    devices = form.get("devices") or []
    _field_label(ws, 11, "", "項　　　目")
    _merge(ws, 11, 3, 11, 13, "内　　　容", fill=LABEL_FILL, border=GRID, alignment=center)
    _set(ws, "N11", len(devices), fill=LABEL_FILL, border=GRID, alignment=center)
    _merge(ws, 11, 15, 11, FORM_LAST_COL, "台", fill=LABEL_FILL, border=GRID, alignment=center)
    row = _write_device_table(ws, devices) + 1
    for offset, height in enumerate(DETAIL_ROW_HEIGHTS):
        ws.row_dimensions[row + offset].height = height
    _field_label(ws, row, 3, "客先装置ID No.")
    _merge(ws, row, 3, row, 5, ("☑ 有り" if form.get("has_customer_id") else "☐ 有り"),
           font=FONT, border=GRID, alignment=center)
    _merge(ws, row, 6, row, 7, "ID No.",
           font=SMALL_FONT, border=GRID, alignment=center)
    _merge(ws, row, 8, row, 14, "", font=FONT, border=GRID, alignment=left)
    _merge(ws, row, 15, row, 16, ("☐ 無し" if form.get("has_customer_id") else "☑ 無し"),
           font=FONT, border=GRID, alignment=center)

    row += 1
    _field_label(ws, row, 4, "搬入先名")
    _merge(ws, row, 3, row, FORM_LAST_COL, form.get("customer", ""),
           font=FONT, border=GRID, alignment=left)
    row += 1
    _field_label(ws, row, 5, "搬入先住所")
    _merge(ws, row, 3, row, FORM_LAST_COL, form.get("address", ""),
           font=FONT, border=GRID, alignment=wrap)
    row += 1
    _field_label(ws, row, 6, "搬入連絡先")
    _merge(ws, row, 3, row, FORM_LAST_COL, form.get("contact", ""),
           font=FONT, border=GRID, alignment=wrap)
    row += 1
    _field_label(ws, row, 7, "搬入日時")
    _merge(ws, row, 3, row, 9, form.get("move_in_date", ""), font=FONT, border=GRID,
           alignment=center, number_format="date")
    _merge(ws, row, 10, row, FORM_LAST_COL, form.get("move_in_time", ""),
           font=FONT, border=GRID, alignment=center)
    row += 1
    _field_label(ws, row, 8, "搬入車両", row + 3)
    vehicles = ["平ボディー", "ユニック車", "パワーゲート車", "その他"]
    chosen = str(form.get("vehicle_type") or "")
    for vehicle_row, label in enumerate(vehicles, row):
        _merge(ws, vehicle_row, 3, vehicle_row, 8,
               ("☑ " if chosen == label else "☐ ") + label,
               font=FONT, border=GRID, alignment=left)
        if vehicle_row < row + 3:
            tonnage = str(form.get("vehicle_tonnage") or "").strip() if chosen == label else ""
            _merge(ws, vehicle_row, 9, vehicle_row, 10, f"{tonnage} t".strip(),
                   font=SMALL_FONT, border=GRID, alignment=center)
            _merge(ws, vehicle_row, 11, vehicle_row, FORM_LAST_COL, border=GRID)
        else:
            _merge(ws, vehicle_row, 9, vehicle_row, FORM_LAST_COL,
                   form.get("vehicle_note", ""), font=SMALL_FONT, border=GRID,
                   alignment=left)
    row += 4

    system_notes = str(form.get("system_notes") or "").splitlines()
    if not system_notes:
        # Keep direct callers using the pre-v1.9 form shape readable.
        if form.get("ship_from"):
            system_notes.append(f"※出荷元：{form.get('ship_from')}")
        if form.get("ship_date"):
            system_notes.append(f"※出荷日：{form.get('ship_date')}")
    notes = _wrap_note_lines(system_notes + str(form.get("notes") or "").splitlines())
    note_start = row
    note_rows = max(MIN_NOTE_ROWS, len(notes))
    note_end = note_start + note_rows - 1
    _field_label(ws, note_start, 9, "特記事項", note_end)
    for note_row in range(note_start, note_end + 1):
        _row_style(ws, note_row, start=3, end=FORM_LAST_COL, height=NOTE_ROW_HEIGHT,
                   border=GRID)
        _merge(ws, note_row, 3, note_row, FORM_LAST_COL,
               notes[note_row - note_start] if note_row - note_start < len(notes) else "",
               font=FONT, border=GRID, alignment=wrap)

    last_row = note_end
    ws.print_area = f"A1:P{last_row}"
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    # Fixed scale lets Excel honor the explicit row breaks.
    ws.page_setup.scale = PRINT_SCALE
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.25, bottom=0.25,
                                  header=0.1, footer=0.1)
    ws.sheet_properties.pageSetUpPr.autoPageBreaks = True
    ws.print_options.horizontalCentered = True
    ws.freeze_panes = "A13"
    ws.oddFooter.center.text = "搬入依頼書　第 &P 頁"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.properties.title = f"搬入依頼書 {form.get('job_no', '')} {form.get('batch', '')}"
    wb.properties.creator = "上海康肯销售订单管理系统"

    return wb


def right_align():
    return Alignment(horizontal="right", vertical="center")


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
