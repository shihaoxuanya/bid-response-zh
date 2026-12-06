"""Shared tender-specified body formatting for new and existing Word documents."""
from math import isfinite

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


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


def explicit_properties(settings, defaults=None):
    """Return detached pPr and rPr containing only explicitly requested settings."""
    if not isinstance(settings, dict):
        raise ValueError("body_format 应为对象")
    unknown = settings.keys() - FIELDS
    if unknown:
        raise ValueError("body_format 未识别的字段：" + "、".join(sorted(unknown)))
    if defaults:
        settings = {**defaults, **settings}
    ppr, rpr = OxmlElement("w:pPr"), OxmlElement("w:rPr")
    for field, slots in (("latin_font", ("ascii", "hAnsi", "cs")), ("east_asia_font", ("eastAsia",))):
        if field in settings:
            name = font_name(settings[field], field)
            for slot in slots:
                rpr.get_or_add_rFonts().set(qn("w:" + slot), name)
    if "size_pt" in settings:
        size = numeric(settings["size_pt"], "size_pt", scale=2)
        if size < 0.5 or size * 2 != int(size * 2):
            raise ValueError("body_format.size_pt 应为正数，按半磅设置")
        for name in ("sz", "szCs"):
            el = OxmlElement("w:" + name)
            el.set(qn("w:val"), str(int(size * 2)))
            rpr.append(el)
    for edge in ("before", "after"):
        field = f"space_{edge}_pt"
        if field in settings:
            value = numeric(settings[field], field, scale=20)
            spacing = ppr.get_or_add_spacing()
            spacing.set(qn("w:" + edge), str(round(value * 20)))
            spacing.set(qn("w:" + edge + "Autospacing"), "0")
    if "alignment" in settings:
        alignment = settings["alignment"]
        if not isinstance(alignment, str) or alignment not in ALIGNMENT:
            raise ValueError("body_format.alignment 可选 left、center、right 或 justify")
        ppr.get_or_add_jc().val = ALIGNMENT[alignment]
    if "line_spacing" in settings:
        line = settings["line_spacing"]
        rules = {"multiple": "auto", "exact": "exact", "at_least": "atLeast"}
        if not isinstance(line, dict) or set(line) != {"mode", "value"} or not isinstance(line["mode"], str) or line["mode"] not in rules:
            raise ValueError("body_format.line_spacing 需要 mode 和 value；mode 可选 multiple、exact 或 at_least")
        units = 240 if line["mode"] == "multiple" else 20
        line_value = round(numeric(line["value"], "line_spacing.value", scale=units) * units)
        if line_value < 1:
            raise ValueError("body_format.line_spacing.value 应为大于零且可表示的行距")
        spacing = ppr.get_or_add_spacing()
        spacing.set(qn("w:line"), str(line_value))
        spacing.set(qn("w:lineRule"), rules[line["mode"]])
    if "first_line_chars" in settings:
        count = numeric(settings["first_line_chars"], "first_line_chars", scale=100)
        ppr.get_or_add_ind().set(qn("w:firstLineChars"), str(round(count * 100)))
    return ppr, rpr


def configure_body(doc, spec):
    settings = spec.get("body_format", {})
    old_counts = {leading_ideographic_spaces(b["text"]) for b in spec["blocks"]
                  if isinstance(b, dict) and b.get("kind") == "paragraph"
                  and isinstance(b.get("text"), str) and b["text"].strip()}
    inferred = next(iter(old_counts)) if len(old_counts) == 1 else 0
    defaults = {"latin_font": "宋体", "east_asia_font": "宋体", "size_pt": 11, "space_before_pt": 0,
                "space_after_pt": 6, "alignment": "left", "line_spacing": {"mode": "multiple", "value": 1.4},
                "first_line_chars": inferred}
    ppr, rpr = explicit_properties(settings, defaults)
    style = doc.styles.add_style(STYLE_NAME, WD_STYLE_TYPE.PARAGRAPH)
    style.element.set(qn("w:styleId"), "BidBody")
    style.base_style = doc.styles["Normal"]
    style.next_paragraph_style = style
    style.quick_style = True
    style.element.extend((ppr, rpr))
    keep_mixed_indents = "first_line_chars" not in settings and len(old_counts) > 1
    return style, keep_mixed_indents
