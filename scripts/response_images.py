"""Embed a selected local figure and keep its caption on the same page."""
from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.exceptions import UnexpectedEndOfFileError, UnrecognizedImageError
from docx.image.image import Image
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from new_output import display_text


def add_figure(document, source_dir, block):
    name = block.get("path")
    if not isinstance(name, str) or not name.strip() or Path(name).is_absolute():
        raise ValueError("图片 path 应为相对于清单的 PNG/JPEG 路径")
    path = (source_dir / name).resolve()
    if not path.is_relative_to(source_dir.resolve()) or path.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
        raise ValueError("请将 PNG/JPEG 放在内容清单所在目录或其子目录")
    caption = block.get("caption", "")
    alt = block.get("alt", caption)
    if not isinstance(caption, str) or not isinstance(alt, str):
        raise ValueError("图片 caption 和 alt 应为文字")
    width_cm = block.get("width_cm", 15)
    if type(width_cm) not in (int, float) or not 0 < width_cm <= 100:
        raise ValueError("图片 width_cm 应为大于 0 且不超过 100 的数字")

    try:
        info = Image.from_file(str(path))
    except (UnrecognizedImageError, UnexpectedEndOfFileError, ZeroDivisionError) as exc:
        raise ValueError(f"图片无法读取，请检查或重新导出：{name}") from exc
    if not info.px_width or not info.px_height:
        raise ValueError(f"图片尺寸无效：{name}")
    section = document.sections[-1]
    max_width = section.page_width - section.left_margin - section.right_margin
    max_height = section.page_height - section.top_margin - section.bottom_margin - Cm(2)
    width = min(Cm(width_cm), max_width, max_height * info.px_width / info.px_height)
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = bool(caption)
    p.paragraph_format.space_after = Pt(2)
    # Explicit square-pixel dimensions preserve the displayed aspect ratio
    # even for screenshots with inconsistent horizontal and vertical DPI.
    shape = p.add_run().add_picture(str(path), width=int(width), height=int(width * info.px_height / info.px_width))
    if alt:
        shape._inline.docPr.set("descr", display_text(alt))
    if caption:
        p = document.add_paragraph(style="Caption")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = False
        p.paragraph_format.keep_together = True
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run(display_text(caption))
        r.font.name = "宋体"
        r._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")
        r.font.size = Pt(10)
        r.font.italic = False
        r.font.bold = False
        r.font.color.rgb = RGBColor.from_string("333333")
