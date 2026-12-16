"""Drawing core from SealAssistant 2.0.1. See assets/SealAssistant-LICENSE.txt."""
import datetime
import math
from functools import lru_cache
from PIL import Image, ImageDraw
import glob
import os
import sys
from pathlib import Path
from PIL import ImageFont


BUNDLED_FONT_NAME = "Noto Serif CJK SC（内蔵・中日対応）"
_BUNDLED_FONT_RELATIVE = Path("assets/fonts/NotoSerifCJKsc-Regular.otf")
_FONT_EXTENSIONS = {".ttf", ".ttc", ".otf", ".otc"}
_MISSING_GLYPH = "\U0010ffff"


def resource_path(*parts: str) -> Path:
    """Return a source or PyInstaller-bundled resource path."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base.joinpath(*parts)


def bundled_font_path() -> str:
    return str(resource_path(*_BUNDLED_FONT_RELATIVE.parts))


def _font_signature(font: ImageFont.FreeTypeFont, character: str) -> tuple:
    mask = font.getmask(character)
    return mask.size, bytes(mask)


def font_supports_text(font: ImageFont.FreeTypeFont, text: str) -> bool:
    """Return whether ``font`` has real glyphs for every printable character."""
    try:
        missing = _font_signature(font, _MISSING_GLYPH)
        return all(
            _font_signature(font, char) != missing
            for char in set(text)
            if char.isprintable() and not char.isspace()
        )
    except Exception:
        return False


def load_cjk_font(path: str | os.PathLike | None, size: int, text: str = ""):
    """Load the selected font, falling back to the bundled CJK font if needed."""
    candidates = [path, bundled_font_path()]
    seen = set()
    for candidate in candidates:
        if not candidate:
            continue
        candidate = os.fspath(candidate)
        if candidate in seen:
            continue
        seen.add(candidate)
        try:
            font = ImageFont.truetype(candidate, max(1, int(size)))
        except Exception:
            continue
        if not text or font_supports_text(font, text):
            return font

    raise ValueError("印章字体缺少所需字符，请调整文字或字体")


def _system_font_paths() -> list[str]:
    if sys.platform == "darwin":
        directories = [
            "/System/Library/Fonts",
            "/Library/Fonts",
            os.path.expanduser("~/Library/Fonts"),
        ]
    elif sys.platform.startswith("win"):
        windows_dir = os.environ.get("WINDIR", r"C:\Windows")
        directories = [
            os.path.join(windows_dir, "Fonts"),
            os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Windows\Fonts"),
        ]
    else:
        directories = [
            "/usr/share/fonts",
            os.path.expanduser("~/.fonts"),
            os.path.expanduser("~/.local/share/fonts"),
        ]

    paths = []
    for directory in directories:
        if not os.path.isdir(directory):
            continue
        for path in glob.iglob(os.path.join(directory, "**", "*"), recursive=True):
            if os.path.isfile(path) and Path(path).suffix.lower() in _FONT_EXTENSIONS:
                paths.append(path)
    return paths


def _font_sort_key(item: tuple[str, str]) -> tuple:
    name = item[0].lower()
    preferences = (
        ("楷", "kai", "kyokasho"),
        ("明朝", "mincho", "serif", "宋", "song"),
        ("丸", "maru", "round"),
        ("ゴシック", "gothic", "sans", "黑", "hei"),
    )
    for index, words in enumerate(preferences):
        if any(word.lower() in name for word in words):
            return index, name
    return len(preferences), name


@lru_cache(maxsize=1)
def list_cjk_fonts() -> list[tuple[str, str]]:
    """Return loadable CJK fonts, with the bundled font as the stable default."""
    bundled = Path(bundled_font_path())
    choices = [(BUNDLED_FONT_NAME, str(bundled))]
    seen_paths = {str(bundled.resolve()) if bundled.exists() else str(bundled)}
    seen_names = {BUNDLED_FONT_NAME}

    paths = _system_font_paths()
    for raw_path in paths:
        path = Path(raw_path)
        try:
            resolved = str(path.resolve())
        except OSError:
            resolved = str(path)
        if resolved in seen_paths:
            continue
        seen_paths.add(resolved)
        try:
            font = ImageFont.truetype(str(path), 24)
            if not font_supports_text(font, "漢字"):
                continue
            family, style = font.getname()
        except Exception:
            continue
        display_name = family if style in ("", "Regular", "標準") else f"{family} {style}"
        if display_name in seen_names:
            continue
        seen_names.add(display_name)
        choices.append((display_name, str(path)))

    return choices[:1] + sorted(choices[1:], key=_font_sort_key)


def app_config_path(app_name: str, filename: str = "config.json") -> Path:
    """Return the conventional per-user configuration path for this platform."""
    if sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    elif sys.platform.startswith("win"):
        base = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming"))
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config"))
    return base / app_name / filename


MM_PER_INCH = 25.4


def _text_layer(text, font, fill, bold=False, italic=False, padding=8):
    bbox = font.getbbox(text)
    w = bbox[2] - bbox[0]
    h = bbox[3] - bbox[1]
    if w <= 0 or h <= 0:
        return None
    layer = Image.new("RGBA", (w + padding * 2, h + padding * 2), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    kw = dict(font=font, fill=fill)
    if bold:
        kw.update(stroke_width=max(1, int(font.size * 0.04)), stroke_fill=fill)
    d.text((padding - bbox[0], padding - bbox[1]), text, **kw)
    if italic:
        shear = 0.30
        w2 = layer.width
        h2 = layer.height
        # horizontal shear
        mtx = (1, shear, -shear * h2 * 0.5, 0, 1, 0)
        layer = layer.transform((w2 + int(h2 * shear), h2), Image.AFFINE, mtx, resample=Image.BICUBIC)
    return layer


def draw_centered_text(img, text, center, font, fill, max_w, bold=False, italic=False):
    """Draw `text` horizontally and upright, centered on `center`.

    Every label is upright and does not follow the circle. If the rendered
    text is wider than `max_w`, it is scaled down to fit the band.
    """
    if not text:
        return
    layer = _text_layer(text, font, fill, bold=bold, italic=italic, padding=10)
    if layer is None:
        return
    if layer.width > max_w:
        scale = max_w / layer.width
        layer = layer.resize(
            (max(1, int(layer.width * scale)), max(1, int(layer.height * scale))),
            Image.LANCZOS)
    cx, cy = center
    img.alpha_composite(layer, (int(cx - layer.width / 2), int(cy - layer.height / 2)))

# --------------------------------------------------------------------------- #
#  Date formatting
# --------------------------------------------------------------------------- #
_WAREKI = [
    (datetime.date(2019, 5, 1), "令和"),
    (datetime.date(1989, 1, 8), "平成"),
    (datetime.date(1926, 12, 25), "昭和"),
    (datetime.date(1912, 7, 30), "大正"),
    (datetime.date(1868, 1, 25), "明治"),
]


def to_wareki(year, month, day):
    value = datetime.date(year, month, day)
    for boundary, name in _WAREKI:
        if value >= boundary:
            era_year = year - boundary.year + 1
            year_text = "元" if era_year == 1 else str(era_year)
            return f"{name}{year_text}.{month}.{day}"
    return f"{year}.{month}.{day}"


def format_date(cfg):
    y, m, dd = cfg["year"], cfg["month"], cfg["day"]
    if cfg.get("era") == "和暦":
        return to_wareki(y, m, dd)
    return f"{y}.{m:02d}.{dd:02d}"


# --------------------------------------------------------------------------- #
#  Seal rendering
# --------------------------------------------------------------------------- #
SS = 4  # supersample factor for anti-aliasing


def render_seal(cfg, dpi=600, max_out=None):
    """Render a seal with an outer frame, dividers, and upright text.

    Active rows are collected top→bottom (department, date, name) and laid out
    dynamically — one row centred, two rows split top/bottom, three rows at the
    three-band proportions. ``cfg["shape"]`` selects circle vs square frame;
    the text layout is shared. Geometry uses a 15 mm reference: frame half-size
    7.36 mm, three-row offsets ±4.15 mm, and label heights of 2.6–2.7 mm."""
    diam_mm = float(cfg["diameter_mm"])
    diam_px = diam_mm / MM_PER_INCH * dpi * SS
    lw_mm = float(cfg.get("line_width_mm", 2)) / 10.0  # stored in 0.1mm units
    lw_px = max(1.0, lw_mm / MM_PER_INCH * dpi * SS)
    shape = cfg.get("shape", "circle")

    size = int(diam_px * 1.02)                  # ~0.14 mm margin, as in the original
    img = Image.new("RGBA", (size, size), (255, 255, 255, 0))
    cx = cy = size / 2
    fill = tuple(int(value) for value in cfg["color"]) + (255,)
    draw = ImageDraw.Draw(img)
    w = int(round(lw_px))
    fpath = cfg.get("font_path")
    bold = cfg.get("bold", False)
    italic = cfg.get("italic", False)

    # outer frame + optional inner frame
    half = diam_px * (7.36 / 15.0)              # frame half-size (circle radius / square half-side)
    if shape == "square":
        draw.rectangle([cx - half, cy - half, cx + half, cy + half], outline=fill, width=w)
    else:
        draw.ellipse([cx - half, cy - half, cx + half, cy + half], outline=fill, width=w)

    content_half = half
    if cfg.get("double_circle", False):
        inset = max(w * 2.4, diam_px * 0.018)
        content_half = max(half * 0.85, half - inset)
        bounds = [
            cx - content_half,
            cy - content_half,
            cx + content_half,
            cy + content_half,
        ]
        if shape == "square":
            draw.rectangle(bounds, outline=fill, width=w)
        else:
            draw.ellipse(bounds, outline=fill, width=w)

    if shape == "square":

        def x_extent(yoff):
            return cx - content_half, cx + content_half
    else:

        def x_extent(yoff):
            chord = math.sqrt(max(content_half * content_half - yoff * yoff, 0))
            return cx - chord, cx + chord

    # active rows, top→bottom: (text, font-height-mm)
    rows = []
    dept = cfg.get("department", "")
    if dept and cfg.get("show_dept", True):
        rows.append((dept, 2.6))
    if cfg.get("show_date", True):
        try:
            dstr = format_date(cfg)
        except Exception:
            dstr = f"{cfg.get('year')}.{cfg.get('month'):02d}.{cfg.get('day'):02d}"
        rows.append((dstr, 2.7))
    name = cfg.get("name", "")
    if name:
        rows.append((name, 2.6))

    n = len(rows)
    if n == 1:
        ys = [0.0]
    elif n == 2:
        ys = [-0.22, 0.22]
    elif n >= 3:
        ys = [-0.277, 0.0, 0.277]
    else:
        ys = []

    # divider lines between consecutive rows
    for i in range(n - 1):
        yoff = (ys[i] + ys[i + 1]) / 2 * diam_px
        x0, x1 = x_extent(yoff)
        draw.line([x0, cy + yoff, x1, cy + yoff], fill=fill, width=w)

    # text rows
    band_w = 2 * content_half * 0.88
    for (text, fs_mm), yoff in zip(rows, ys):
        font = load_cjk_font(fpath, int(diam_px * (fs_mm / 15.0)), text)
        draw_centered_text(img, text, (cx, cy + yoff * diam_px), font, fill, band_w, bold, italic)

    # downscale (anti-alias)
    out = img.resize((max(1, size // SS), max(1, size // SS)), Image.LANCZOS)
    if max_out:
        scale = min(1.0, max_out / max(out.width, out.height))
        if scale < 1.0:
            out = out.resize((max(1, int(out.width * scale)), max(1, int(out.height * scale))),
                             Image.LANCZOS)
    return out
