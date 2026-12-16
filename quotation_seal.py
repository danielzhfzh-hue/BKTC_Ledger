"""Local-only, constrained bridge to the standalone SealAssistant renderer."""
import datetime as dt
import json
from io import BytesIO
from threading import Lock

from openpyxl.drawing.image import Image as SheetImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import cm_to_EMU

import seal_renderer as renderer

_DRAW_LOCK = Lock()
FLAGS = ("show_dept", "show_date", "double_circle", "italic", "bold")


def assistant_profile():
    path = renderer.app_config_path("SealAssistant")
    if not path.is_file():
        raise ValueError("未找到本机印章助手配置，请在此直接填写印章。")
    data = json.loads(path.read_text(encoding="utf-8"))
    profile = {k: data[k] for k in (*FLAGS, "department", "name", "diameter_mm",
               "line_width_mm", "shape", "era", "dpi", "color", "font") if k in data}
    if data.get("lock_date"):
        profile["date"] = dt.date(data["year"], data["month"], data["day"]).isoformat()
    return profile


def render(settings):
    if not isinstance(settings, dict):
        raise ValueError("印章参数无效")
    cfg = {k: settings.get(k, k not in ("bold", "italic")) for k in FLAGS}
    if not all(isinstance(v, bool) for v in cfg.values()):
        raise ValueError("印章选项无效")
    for key in ("department", "name"):
        text = settings.get(key, "")
        if not isinstance(text, str) or not text.isprintable() or len(text) > 24:
            raise ValueError("姓名和部门请使用不超过 24 字的单行文本")
        cfg[key] = text.strip()
    if not cfg["name"] and not cfg["show_date"] and not (cfg["show_dept"] and cfg["department"]):
        raise ValueError("请填写姓名、部门或显示日期")
    if cfg["show_date"]:
        try:
            date = dt.date.fromisoformat(str(settings.get("date", "")))
        except ValueError:
            raise ValueError("请选择正确的印章日期") from None
        cfg.update(year=date.year, month=date.month, day=date.day)
    cfg["shape"] = settings.get("shape", "circle")
    cfg["era"] = settings.get("era", "西暦")
    position = settings.get("position", "signature")
    if (cfg["shape"] not in ("circle", "square") or cfg["era"] not in ("西暦", "和暦")
            or position not in ("signature", "header")):
        raise ValueError("印章形状、日期格式或位置无效")
    size = cfg["diameter_mm"] = float(settings.get("diameter_mm", 15))
    cfg["line_width_mm"] = float(settings.get("line_width_mm", 2))
    dpi = settings.get("dpi", 600)
    if not 5 <= size <= 30 or not 1 <= cfg["line_width_mm"] <= 20 or dpi not in (150, 300, 600, 1200):
        raise ValueError("印章尺寸应为 5–30 mm，线宽应为 0.1–2 mm")
    color = settings.get("color", [192, 0, 0])
    if not isinstance(color, list) or len(color) != 3 or not all(type(c) is int and 0 <= c <= 255 for c in color):
        raise ValueError("印章颜色无效")
    cfg["color"] = color
    font = settings.get("font")
    if font and font != renderer.BUNDLED_FONT_NAME:
        cfg["font_path"] = dict(renderer.list_cjk_fonts()).get(font)
    with _DRAW_LOCK:
        image = renderer.render_seal(cfg, dpi=dpi)
        png = BytesIO()
        image.save(png, "PNG", dpi=(dpi, dpi))
    return png.getvalue(), size, position


def embed(sheet, signature_row, stamp):
    png, size, position = stamp
    # Use the same physical extent for any PNG resolution. H is 18 characters wide.
    side = cm_to_EMU(size / 10)
    if position == "header":
        first = 4
        height = max(21, (size + 2) * 72 / 25.4 / 3)
        for row in range(4, 7):
            sheet.row_dimensions[row].height = height
        offset = (height * 3 * 12700 - side) / 2
    else:
        first = signature_row - 1
        sheet.row_dimensions[first].height = (size + 2) * 72 / 25.4
        offset = 36000
    marker = AnchorMarker(col=7, row=first - 1, colOff=max(0, (126 * 9525 - side) // 2),
                          rowOff=round(offset))
    image = SheetImage(BytesIO(png))
    image.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(side, side))
    sheet.add_image(image)
