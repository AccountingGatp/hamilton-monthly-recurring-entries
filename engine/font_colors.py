from xml.etree import ElementTree

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.styles.colors import COLOR_INDEX

THEME_SLOTS = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2",
               "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def theme_colors(workbook):
    if not workbook.loaded_theme:
        return {}
    theme = ElementTree.fromstring(workbook.loaded_theme)
    scheme = theme.find(f".//{DRAWING}clrScheme")
    if scheme is None:
        return {}
    colors = {}
    for index, slot in enumerate(THEME_SLOTS):
        item = scheme.find(DRAWING + slot)
        if item is not None and len(item):
            colors[index] = item[0].get("lastClr") or item[0].get("val")
    return colors


def is_red(color, theme, palette):
    if color is None:
        return False
    if color.type == "rgb":
        value = color.rgb
    elif color.type == "indexed" and 0 <= color.indexed < len(palette):
        value = palette[color.indexed]
    elif color.type == "theme":
        value = theme.get(color.theme)
    else:
        return False
    if not value:
        return False
    r, g, b = (int(value[-6:][i:i + 2], 16) for i in (0, 2, 4))
    # Tint changes lightness, so also check that the displayed red remains distinguishable.
    tint = color.tint
    if tint:
        r, g, b = (round(v * (1 + tint) if tint < 0 else v + (255 - v) * tint) for v in (r, g, b))
    return r >= 90 and r > 1.45 * max(g, b) and abs(g - b) <= 0.35 * (r - min(g, b))


def has_red_text(cell, theme, palette=COLOR_INDEX):
    value = cell.value
    if value is None or not str(value).strip():
        return False
    default = cell.font.color if cell.font else None
    if isinstance(value, CellRichText):
        return any(str(part).strip() and is_red(
            part.font.color if isinstance(part, TextBlock) and part.font.color else default,
            theme, palette) for part in value)
    return is_red(default, theme, palette)
