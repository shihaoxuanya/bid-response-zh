"""Shared paragraph appearance for the editable prose in a newly composed response."""
from math import isfinite

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Pt


STYLE_NAME = "投标正文"
ALIGNMENT = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
FIELDS = {
    "east_asia_font", "latin_font", "size_pt", "space_before_pt",
    "space_after_pt", "line_spacing", "alignment", "first_line_chars",
}


def numeric(value, field, *, scale=1):
    # Word stores these measures as nonnegative 32-bit integers in field-specific units.
    if type(value) not in (int, float) or not 0 <= value <= 2147483647 / scale or not isfinite(value):
        raise ValueError(f"body_format.{field} 需要 Word 可存储的非负有限数值")
    return value


def font_name(value, field):
    if not isinstance(value, str) or not value.strip() or any(ord(c) < 32 for c in value):
        raise ValueError(f"body_format.{field} 需要有效字体名称")
    return value.strip()


def leading_ideographic_spaces(text):
    return len(text) - len(text.lstrip("\u3000"))


def set_char_indent(element, count):
    ind = element.get_or_add_pPr().get_or_add_ind()
    ind.set(qn("w:firstLineChars"), str(round(count * 100)))


def configure_body(doc, spec):
    settings = spec.get("body_format", {})
    if not isinstance(settings, dict):
        raise ValueError("body_format 应为对象")
    unknown = settings.keys() - FIELDS
    if unknown:
        raise ValueError("body_format 未识别的字段：" + "、".join(sorted(unknown)))

    style = doc.styles.add_style(STYLE_NAME, WD_STYLE_TYPE.PARAGRAPH)
    style.element.set(qn("w:styleId"), "BidBody")
    style.base_style = doc.styles["Normal"]
    style.element.get_or_add_next().val = style.style_id
    style.quick_style = True
    native = style.element.get_or_add_rPr().get_or_add_rFonts()
    latin = font_name(settings.get("latin_font", "宋体"), "latin_font")
    for key in ("ascii", "hAnsi", "cs"):
        native.set(qn("w:" + key), latin)
    native.set(qn("w:eastAsia"), font_name(settings.get("east_asia_font", "宋体"), "east_asia_font"))
    size = numeric(settings.get("size_pt", 11), "size_pt", scale=2)
    if size < 0.5 or size * 2 != int(size * 2):
        raise ValueError("body_format.size_pt 应为正数，按半磅设置")
    style.font.size = Pt(size)

    fmt = style.paragraph_format
    fmt.space_before = Pt(numeric(settings.get("space_before_pt", 0), "space_before_pt", scale=20))
    fmt.space_after = Pt(numeric(settings.get("space_after_pt", 6), "space_after_pt", scale=20))
    alignment = settings.get("alignment", "left")
    if not isinstance(alignment, str) or alignment not in ALIGNMENT:
        raise ValueError("body_format.alignment 可选 left、center、right 或 justify")
    fmt.alignment = ALIGNMENT[alignment]
    line = settings.get("line_spacing", {"mode": "multiple", "value": 1.4})
    if not isinstance(line, dict) or set(line) != {"mode", "value"} or line["mode"] not in ("multiple", "exact", "at_least"):
        raise ValueError("body_format.line_spacing 需要 mode 和 value；mode 可选 multiple、exact 或 at_least")
    multiple = line["mode"] == "multiple"
    units = 240 if multiple else 20
    spacing = numeric(line["value"], "line_spacing.value", scale=units)
    if round(spacing * units) < 1:
        raise ValueError("body_format.line_spacing.value 应为大于零且可表示的行距")
    if multiple:
        fmt.line_spacing = float(spacing)
    else:
        fmt.line_spacing = Pt(spacing)
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY if line["mode"] == "exact" else WD_LINE_SPACING.AT_LEAST

    old_counts = {leading_ideographic_spaces(b["text"]) for b in spec["blocks"]
                  if isinstance(b, dict) and b.get("kind") == "paragraph"
                  and isinstance(b.get("text"), str) and b["text"].strip()}
    inferred = next(iter(old_counts)) if len(old_counts) == 1 else 0
    indent = numeric(settings.get("first_line_chars", inferred), "first_line_chars", scale=100)
    set_char_indent(style.element, indent)
    keep_mixed_indents = "first_line_chars" not in settings and len(old_counts) > 1
    return style, keep_mixed_indents
