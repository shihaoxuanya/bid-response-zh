"""Compose editable free-format sections. Fixed forms use fill_form.py."""
import argparse
import json
from pathlib import Path
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from new_output import display_text, publish


NUMBER_PART = r"(?:[0-9０-９]+|[零〇一二两三四五六七八九十百千万]+)"
SECTION_NUMBER = rf"{NUMBER_PART}(?:[.．/／\-－–—]{NUMBER_PART})*"
ATTACHMENT_HEADING = re.compile(
    rf"^[ \t\u3000]*附件[ \t\u3000]*[:：]?[ \t\u3000]*(?:[（(](?P<bracketed>{SECTION_NUMBER})[）)]"
    rf"[ \t\u3000]*[.．、:：]?[ \t\u3000]*|(?P<number>{SECTION_NUMBER})"
    rf"(?:[ \t\u3000]*[.．、:：)）\-－–—][ \t\u3000]*|[ \t\u3000]+))"
    r"(?P<title>[^\s.．、:：)）\-－–—].*)$"
)
FILE_TITLE = re.compile(r"\.(?=[a-z0-9]*[a-z])([a-z0-9]+)$", re.IGNORECASE | re.ASCII)
# A bare “附件12.pdf” is a file; in “附件12.SLA” the dot introduces an English heading.
FILE_SUFFIXES = set("pdf ofd doc docx docm dot dotx xls xlsx xlsm xlsb csv tsv ppt pptx rtf txt md "
                    "png jpg jpeg tif tiff bmp svg gif zip rar 7z gz tar xml json html htm dwg dxf "
                    "mp3 mp4 eml msg cer p7s bid zbs zbzf tbzf".split())


def require_text(value, label):
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{label} 需要非空文本")
    return value


def title_text(text, numbered=False):
    match = ATTACHMENT_HEADING.fullmatch(text)
    suffix = FILE_TITLE.search(text.rstrip())
    if suffix and (not match or suffix.start(1) > match.start("title") or suffix[1].lower() in FILE_SUFFIXES):
        return text
    if numbered and match and not re.fullmatch(SECTION_NUMBER, match["title"].strip()):
        text = f"{match['number'] or match['bracketed']}. {match['title']}"
    return display_text(text)


def heading_text(block):
    text = require_text(block.get("text"), "text")
    preserve = block.get("preserve_heading", False)
    if type(preserve) is not bool:
        raise ValueError("preserve_heading 应为 true 或 false")
    return text if preserve else title_text(text, numbered=True)


def font(style, name, size, bold=False):
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor.from_string("171717")
    fonts = style.element.get_or_add_rPr().rFonts
    for key in list(fonts.attrib):
        if key.lower().endswith("theme"):
            del fonts.attrib[key]
    fonts.set(qn("w:eastAsia"), name)


def add_table(doc, block):
    headers = block.get("headers")
    rows = block.get("rows")
    if not isinstance(headers, list) or not headers or not all(isinstance(x, str) for x in headers):
        raise ValueError("headers 应为非空的文字列表")
    if not isinstance(rows, list) or any(not isinstance(row, list) or len(row) != len(headers) for row in rows):
        raise ValueError("表格每行的单元格数应与表头一致")
    labels = ["".join(h.split()) for h in headers]
    response_table = block.get("role") == "response_deviation"
    if "role" not in block:
        deviation_labels = [h for h in labels if "偏离" in h or "偏差" in h]
        combined_label = any("响应" in h or "应答" in h for h in deviation_labels)
        has_clause = any(any(term in h for term in ("招标", "采购", "条款", "技术要求", "商务要求")) for h in labels)
        has_bid = any(any(term in h for term in ("响应", "应答", "投标", "拟供")) for h in labels)
        response_table = combined_label or (bool(deviation_labels) and has_clause and has_bid)
    weights = block.get("widths", [1] * len(headers))
    if not isinstance(weights, list) or len(weights) != len(headers) or any(type(x) not in (int, float) or not 0 < x < 10000 for x in weights):
        raise ValueError("widths 应为与表头等长的正数列表")
    widths = [Cm(16.5 * weight / sum(weights)) for weight in weights]
    table = doc.add_table(rows=0, cols=len(headers))
    table.style = "Table Grid"
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        line = OxmlElement("w:" + edge)
        line.set(qn("w:val"), "single")
        line.set(qn("w:sz"), "4")
        line.set(qn("w:color"), "000000")
        borders.append(line)
    table._tbl.tblPr.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for column, width in zip(table.columns, widths):
        column.width = width
    for index, values in enumerate([headers] + rows):
        row = table.add_row()
        if not index:
            row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for cell, value, width in zip(row.cells, values, widths):
            if not isinstance(value, (str, int, float)) or isinstance(value, bool):
                raise ValueError("单元格应为文字或数字，空白请传空字符串")
            cell.width = width
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.space_before = Pt(3)
            run = p.add_run(display_text(str(value)))
            if response_table:
                shading = OxmlElement("w:shd")
                shading.set(qn("w:val"), "clear")
                shading.set(qn("w:fill"), "FFFFFF" if index else "D7D7D7")
                cell._tc.get_or_add_tcPr().insert_element_before(shading, "w:vAlign")
                run.font.color.rgb = RGBColor.from_string("000000")
                if index == 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                run.bold = index == 0


def compose(source):
    spec = json.loads(source.read_text(encoding="utf-8-sig"))
    if not isinstance(spec, dict) or not isinstance(spec.get("blocks"), list) or not spec["blocks"]:
        raise ValueError("需要含有非空 blocks 列表的对象")
    doc = Document()
    doc.core_properties.author = "作者"
    doc.core_properties.last_modified_by = "作者"
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.25)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    normal = doc.styles["Normal"]
    font(normal, "宋体", 11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.4
    for style, size in [("Title", 22), ("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12), ("Heading 4", 11)]:
        font(doc.styles[style], "黑体", size, True)
        doc.styles[style].paragraph_format.keep_with_next = True
        ppr = doc.styles[style].element.get_or_add_pPr()
        for border in ppr.findall(qn("w:pBdr")):
            ppr.remove(border)
    if "title" in spec:
        doc.add_paragraph(title_text(require_text(spec["title"], "title")), "Title")
    for index, block in enumerate(spec["blocks"], 1):
        try:
            if not isinstance(block, dict):
                raise ValueError("内容块需要为对象")
            kind = block.get("kind")
            if kind == "heading":
                level = block.get("level", 1)
                if type(level) is not int or not 1 <= level <= 4:
                    raise ValueError("标题等级应为 1 至 4")
                doc.add_heading(heading_text(block), level)
            elif kind == "paragraph":
                text = require_text(block.get("text"), "text")
                p = doc.add_paragraph(display_text(text))
                indent_chars = len(text) - len(text.lstrip("\u3000"))
                if indent_chars:
                    p._p.get_or_add_pPr().get_or_add_ind().set(qn("w:firstLineChars"), str(indent_chars * 100))
            elif kind == "table":
                add_table(doc, block)
            elif kind == "image":
                path = (source.parent / require_text(block.get("path"), "path")).resolve()
                if not path.is_relative_to(source.parent.resolve()) or path.suffix.lower() not in (".png", ".jpg", ".jpeg"):
                    raise ValueError("请将 PNG/JPEG 放在内容清单所在目录或其子目录")
                doc.add_picture(str(path), width=Cm(15))
                if block.get("caption"):
                    doc.add_paragraph(display_text(require_text(block["caption"], "caption")))
            elif kind == "page_break":
                doc.add_page_break()
            else:
                raise ValueError(f"未知内容类型 {kind}")
        except (ValueError, OSError) as exc:
            raise ValueError(f"第 {index} 个内容块：{exc}") from exc
    return doc


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    try:
        document = compose(args.source)
        publish(args.output, ".docx", document.save)
    except (ValueError, OSError) as exc:
        parser.exit(2, str(exc) + "\n")


if __name__ == "__main__":
    main()

