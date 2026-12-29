"""Compose editable free-format sections. Fixed forms use fill_form.py."""
import argparse
from itertools import accumulate
import json
from pathlib import Path
import re

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from body_style import STYLE_NAME, configure_body, leading_ideographic_spaces, set_char_indent
from new_output import display_text, normalize_padding, publish
from response_images import add_figure
from word_outline import CHINESE_PREFIX, DECIMAL_PREFIX, MEASURE, add_toc, bind_outline, legacy_prefix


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


def is_file_title(text, match):
    if re.match(r"^(?:[a-zA-Z]:[\\/]|\\\\|/)", text):
        return True
    suffix = FILE_TITLE.search(text.rstrip())
    return suffix and (not match or suffix.start(1) > match.start("title") or suffix[1].lower() in FILE_SUFFIXES)


def title_text(text, numbered=False):
    match = ATTACHMENT_HEADING.fullmatch(text)
    if is_file_title(text, match):
        return text
    if numbered and match and not re.fullmatch(SECTION_NUMBER, match["title"].strip()):
        text = f"{match['number'] or match['bracketed']}. {match['title']}"
    return display_text(text)


def heading_text(block):
    text = require_text(block.get("text"), "text")
    preserve = block.get("preserve_heading", False)
    if type(preserve) is not bool:
        raise ValueError("preserve_heading 应为 true 或 false")
    if preserve or is_file_title(text, ATTACHMENT_HEADING.fullmatch(text)):
        return text
    # Keep the delimiter while migrating old headings padded with fullwidth spaces.
    text = re.sub(r"^\s*([0-9０-９]+(?:[.．][0-9０-９]+)*)[ \t\u3000]+", r"\1 ", text)
    return title_text(text, numbered=True)


def sparse_procurement_headings(blocks):
    """Identify nonconsecutive external labels within the same parent chapter."""
    parents = {}
    siblings = {}
    for index, block in enumerate(blocks, 1):
        if not isinstance(block, dict) or block.get("kind") != "heading":
            continue
        level, text = block.get("level", 1), block.get("text")
        if type(level) is not int or not 1 <= level <= 4 or not isinstance(text, str):
            continue
        parents = {depth: pos for depth, pos in parents.items() if depth < level}
        parent = max(parents.values(), default=0)
        parents[level] = index
        if not (ATTACHMENT_HEADING.fullmatch(text) or CHINESE_PREFIX.fullmatch(text)):
            continue
        label = legacy_prefix(title_text(text, numbered=True), level)
        if label:
            siblings.setdefault((parent, level), []).append((index, label[0]))
    fixed = {}
    for group in siblings.values():
        labels = [parts for _, parts in group]
        if any(a[:-1] != b[:-1] or b[-1] != a[-1] + 1 for a, b in zip(labels, labels[1:])):
            fixed.update(group)
    return fixed


def configure_series(doc, source_styles, members, anchor, forced_starts):
    """Keep external chapter labels fixed while their editable subheadings count locally."""
    key, offset, parent_numbers = anchor
    styles = source_styles[offset:]
    starts = [1] * len(styles)
    formats = {}
    if offset:
        styles = []
        for i, base in enumerate(source_styles[offset:]):
            style = doc.styles.add_style(f"分节 {key} 标题 {offset + i + 1}", WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = base
            style.next_paragraph_style = doc.styles[STYLE_NAME]
            styles.append(style)
            prefix = ".".join(str(n) for n in parent_numbers)
            counters = ".".join("%" + str(n) for n in range(1, i + 2))
            formats[i] = ("decimal", prefix + "." + counters)
    planned = {}
    seen = set()
    for index, level, text, parsed in members:
        local = level - offset
        if parsed:
            parts, text, (kind, pattern) = parsed
            if local not in seen:
                numbers = dict(enumerate(parts, level - len(parts) + 1))
                for d, value in numbers.items():
                    if d > offset and d - offset not in seen:
                        starts[d - offset - 1] = value
                if offset:
                    parents = dict(enumerate(parent_numbers, offset - len(parent_numbers) + 1))
                    parents.update(numbers)
                    def label(match):
                        d = int(match[1])
                        return str(parents[d]) if d <= offset else "%" + str(d - offset)
                    pattern = re.sub(r"%([1-9])", label, pattern)
                formats[local - 1] = (kind, pattern)
        seen.add(local)
        planned[index] = (styles[local - 1], text, False)
    # A separately bound attachment can keep its label outside the four counters.
    if not offset and parent_numbers:
        prefix = ".".join(str(n) for n in parent_numbers)
        for i in range(len(styles)):
            counters = ".".join("%" + str(n) for n in range(1, i + 2))
            formats[i] = ("decimal", prefix + "." + counters)
    bind_outline(doc, styles, forced_starts if forced_starts is not None else starts, formats)
    for level, style in enumerate(styles, offset):
        style.element.get_or_add_pPr().find(qn("w:outlineLvl")).set(qn("w:val"), str(level))
    return planned


def prepare_headings(doc, spec):
    """Plan list styles before writing paragraphs, including old numbered JSON headings."""
    styles = [doc.styles[f"Heading {n}"] for n in range(1, 5)]
    headings = {}
    sparse = sparse_procurement_headings(spec["blocks"])
    label = spec.get("heading_prefix", "")
    if not isinstance(label, str) or (label and not re.fullmatch(r"[0-9]+(?:\.[0-9]+)*", label)):
        raise ValueError("heading_prefix 应为无末尾句点的固定数字前缀，如 10 或 2.1")
    base = (0, 0, tuple(label.split(".")) if label else ())
    series = {base: []}
    anchors = {}
    previous_level = 0
    for index, block in enumerate(spec["blocks"], 1):
        if not isinstance(block, dict) or block.get("kind") != "heading":
            continue
        try:
            level = block.get("level", 1)
            if type(level) is not int or not 1 <= level <= len(styles):
                raise ValueError("标题等级应为 1 至 4")
            text = heading_text(block)
            attachment = ATTACHMENT_HEADING.fullmatch(block["text"])
            anchors = {d: anchor for d, anchor in anchors.items() if d < level}
            current = anchors[max(anchors)] if anchors else base
            fixed = index in sparse or block.get("preserve_heading", False) or is_file_title(block["text"], attachment)
            prefix = None if fixed else legacy_prefix(text, level)
            # Preserve nonsequential external identifiers (e.g. an attachment 4-2)
            # or an explicit label incompatible with the supplied heading depth.
            if not prefix and not fixed:
                numeric = DECIMAL_PREFIX.fullmatch(text)
                fixed = bool(attachment or CHINESE_PREFIX.fullmatch(text) or
                             (numeric and not (numeric["sep"].isspace() and MEASURE.match(numeric["title"]))))
            if fixed:
                headings[index] = (styles[level - 1], text, True)
                numbers = sparse.get(index)
                if numbers is None and block.get("preserve_heading") and not is_file_title(text, attachment):
                    # Keep the fixed title verbatim. Its number only scopes its children.
                    parsed = legacy_prefix(title_text(text, numbered=True), level)
                    if parsed:
                        numbers = parsed[0]
                        if len(numbers) == 1 and level > 1 and current[1] == level - 1:
                            numbers = current[2] + numbers
                if numbers:
                    anchors[level] = (index, level, numbers)
            else:
                if level > previous_level + 1:
                    raise ValueError(f"自拟标题跳级，缺少上级标题（{level - 1} 级）")
                series.setdefault(current, []).append((index, level, text, prefix))
            previous_level = level
        except ValueError as exc:
            raise ValueError(f"第 {index} 个内容块：{exc}") from exc
    for anchor, members in series.items():
        starts = spec.get("heading_starts") if anchor == base else None
        headings.update(configure_series(doc, styles, members, anchor, starts))
    return headings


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
    labels = ["".join(display_text(h).split()) for h in headers]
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
    # Word stores percentages in fiftieths of a percent. Round the boundaries
    # so all column shares together still occupy exactly 100% of the table.
    total_weight = sum(weights)
    boundaries = [0] + [round(5000 * value / total_weight) for value in accumulate(weights)]
    shares = [right - left for left, right in zip(boundaries, boundaries[1:])]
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
    table.autofit = True
    preferred_width = table._tbl.tblPr.find(qn("w:tblW"))
    preferred_width.set(qn("w:type"), "pct")
    preferred_width.set(qn("w:w"), "5000")
    # Seed the grid at the current section width for readers using the cached layout.
    grid_width = sum(column.width for column in table.columns)
    for column, share in zip(table.columns, shares):
        column.width = round(grid_width * share / 5000)
    for index, values in enumerate([headers] + rows):
        row = table.add_row()
        if not index:
            row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for cell, value, share in zip(row.cells, values, shares):
            if not isinstance(value, (str, int, float)) or isinstance(value, bool):
                raise ValueError("单元格应为文字或数字，空白请传空字符串")
            preferred_width = cell._tc.get_or_add_tcPr().get_or_add_tcW()
            preferred_width.type = "pct"
            preferred_width.w = share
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
    # Resolve layout markers before inferring body indents and parsing typed outline numbers.
    for block in spec["blocks"]:
        if not isinstance(block, dict) or not isinstance(block.get("text"), str):
            continue
        if block.get("kind") == "paragraph":
            block["text"] = normalize_padding(block["text"])
        elif block.get("kind") == "heading" and not block.get("preserve_heading"):
            text = normalize_padding(block["text"])
            if not is_file_title(text, ATTACHMENT_HEADING.fullmatch(text)):
                block["text"] = text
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
    body_style, keep_mixed_indents = configure_body(doc, spec)
    for style, size in [("Title", 22), ("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12), ("Heading 4", 11)]:
        font(doc.styles[style], "黑体", size, True)
        doc.styles[style].next_paragraph_style = body_style
        doc.styles[style].paragraph_format.keep_with_next = True
        ppr = doc.styles[style].element.get_or_add_pPr()
        for border in ppr.findall(qn("w:pBdr")):
            ppr.remove(border)
    if "title" in spec:
        doc.add_paragraph(title_text(require_text(spec["title"], "title")), "Title")
    headings = prepare_headings(doc, spec)
    for index, block in enumerate(spec["blocks"], 1):
        try:
            if not isinstance(block, dict):
                raise ValueError("内容块需要为对象")
            kind = block.get("kind")
            if kind == "heading":
                style, text, fixed = headings[index]
                heading = doc.add_paragraph(text, style=style)
                if fixed:
                    heading._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
            elif kind == "toc":
                add_toc(doc, block.get("depth", 3), block.get("title", "目录"))
            elif kind == "paragraph":
                text = require_text(block.get("text"), "text")
                p = doc.add_paragraph(display_text(text), style=body_style)
                if keep_mixed_indents and (indent := leading_ideographic_spaces(text)):
                    set_char_indent(p._p, indent)
            elif kind == "table":
                add_table(doc, block)
            elif kind == "image":
                add_figure(doc, source.parent, block)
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

