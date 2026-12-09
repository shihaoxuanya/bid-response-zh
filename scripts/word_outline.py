"""Native Word outline lists bound to paragraph styles and an updateable TOC."""
import re

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.parts.numbering import NumberingPart
from docx.shared import Pt

from new_output import display_text


def element(tag, **attrs):
    node = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        node.set(qn("w:" + key), str(value))
    return node


def numbering_root(document):
    part = document.part
    try:
        return part.part_related_by(RT.NUMBERING).element
    except KeyError:
        root = element("numbering")
        name = part.package.next_partname("/word/numbering%d.xml")
        numbering = NumberingPart(name, CT.WML_NUMBERING, root, part.package)
        part.relate_to(numbering, RT.NUMBERING)
        return root


def bind_outline(document, styles, starts=None, formats=None):
    """Bind consecutive paragraph styles to one new list. Existing lists are untouched."""
    if not 1 <= len(styles) <= 9:
        raise ValueError("编号需要一至九级段落样式")
    if starts is None:
        starts = [1] * len(styles)
    if not isinstance(starts, (list, tuple)) or len(starts) != len(styles) or any(
            type(n) is not int or not 1 <= n <= 32767 for n in starts):
        raise ValueError("各级编号起始值应为 1 至 32767 的整数，且数量与样式级数一致")
    root = numbering_root(document)
    abstract_id = max((int(n.get(qn("w:abstractNumId"))) for n in root.findall(qn("w:abstractNum"))), default=-1) + 1
    num_id = max((int(n.get(qn("w:numId"))) for n in root.findall(qn("w:num"))), default=0) + 1
    abstract = element("abstractNum", abstractNumId=abstract_id)
    abstract.append(element("multiLevelType", val="multilevel"))
    for i, style in enumerate(styles):
        default_pattern = ".".join("%" + str(n) for n in range(1, i + 2)) + ("." if i == 0 else "")
        fmt, pattern = formats.get(i, ("decimal", default_pattern)) if formats else ("decimal", default_pattern)
        level = element("lvl", ilvl=i)
        level.append(element("start", val=starts[i]))
        level.append(element("numFmt", val=fmt))
        # Omitting lvlRestart restarts on the previous level. Some Word versions
        # discard the entire level for an explicit equivalent restart value.
        level.append(element("pStyle", val=style.style_id))
        if i and fmt == "decimal" and formats and any(formats.get(k, ("decimal", ""))[0] != "decimal" for k in range(i)):
            level.append(element("isLgl"))
        level.append(element("suff", val="space"))
        level.append(element("lvlText", val=pattern))
        level.append(element("lvlJc", val="left"))
        abstract.append(level)
        props = style.element.get_or_add_pPr()
        num_props = props.get_or_add_numPr()
        num_props.get_or_add_ilvl().val = i
        num_props.get_or_add_numId().val = num_id
        outline = props.find(qn("w:outlineLvl"))
        if outline is None:
            props.insert_element_before(element("outlineLvl", val=i), "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")
        else:
            outline.set(qn("w:val"), str(i))
    root.insert_element_before(abstract, "w:num", "w:numIdMacAtCleanup")
    num = element("num", numId=num_id)
    num.append(element("abstractNumId", val=abstract_id))
    root.insert_element_before(num, "w:numIdMacAtCleanup")
    return num_id


def add_toc(document, depth=3, title="目录"):
    if type(depth) is not int or not 1 <= depth <= 9:
        raise ValueError("目录深度 depth 应为 1 至 9")
    if not isinstance(title, str):
        raise ValueError("目录标题 title 应为文字")
    title = display_text(title)
    if title.strip():
        caption = document.add_paragraph()
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        caption.paragraph_format.keep_with_next = True
        caption.paragraph_format.space_after = Pt(8)
        run = caption.add_run(title)
        run.bold = True
        run.font.size = Pt(16)
    p = document.add_paragraph()
    p.add_run()._r.append(element("fldChar", fldCharType="begin", dirty="true"))
    instruction = element("instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = r' TOC \o "1-%d" \h \z \u ' % depth
    p.add_run()._r.append(instruction)
    p.add_run()._r.append(element("fldChar", fldCharType="separate"))
    p.add_run("请在 Word 或 WPS 中更新目录")
    p.add_run()._r.append(element("fldChar", fldCharType="end"))
    settings = document.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        settings.insert_element_before(element("updateFields", val="true"), "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat")
    else:
        update.set(qn("w:val"), "true")
    return p


DECIMAL_PREFIX = re.compile(r"^\s*(?P<num>[0-9０-９]+(?:[.．][0-9０-９]+)*)(?P<sep>[.．](?![0-9０-９])[ \t]*|、[ \t]*|[ \t]+)(?P<title>\S.*)$")
CN_DIGITS = "零〇一二两三四五六七八九十百千万"
CHINESE_PREFIX = re.compile(rf"^\s*(?:第(?P<chapter>[{CN_DIGITS}0-9０-９]+)(?P<unit>[章节篇])|(?P<plain>[{CN_DIGITS}]+)(?P<sep>[、.．]))\s*(?P<title>\S.*)$")
MEASURE = re.compile(r"^(?:小时|分钟|秒|天|年|个月|人天|套|台|个|条|米|兆|千瓦|(?:[kmgt]?i?b|[kmgt]?hz|[kmgt]?bps)(?![a-z]))", re.I)


def chinese_integer(text):
    if text.isdecimal():
        return int(text)
    digits = dict(zip("零〇一二两三四五六七八九", (0, 0, 1, 2, 2, 3, 4, 5, 6, 7, 8, 9)))
    units = {"十": 10, "百": 100, "千": 1000}
    total = subtotal = digit = 0
    for char in text:
        if char in digits:
            digit = digits[char]
        elif char == "万":
            total += (subtotal + digit) * 10000
            subtotal = digit = 0
        else:
            subtotal += (digit or 1) * units[char]
            digit = 0
    return total + subtotal + digit


def legacy_prefix(text, level):
    """Recognize a typed outline label only at a word boundary or explicit delimiter."""
    m = DECIMAL_PREFIX.fullmatch(text)
    if m:
        parts = tuple(int(n) for n in re.split("[.．]", m["num"]))
        if len(parts) not in (1, level) or any(not 1 <= n <= 32767 for n in parts):
            return None
        if m["sep"].isspace() and MEASURE.match(m["title"]):
            return None
        pattern = ".".join("%" + str(n) for n in range(level - len(parts) + 1, level + 1))
        if m["sep"].strip():
            pattern += m["sep"].strip()
        return parts, m["title"], ("decimal", pattern)
    m = CHINESE_PREFIX.fullmatch(text)
    if m:
        token = m["chapter"] or m["plain"]
        value = chinese_integer(token)
        if 1 <= value <= 32767:
            label = "%" + str(level)
            pattern = "第" + label + m["unit"] if m["chapter"] else label + m["sep"]
            return (value,), m["title"], ("decimal" if token.isdecimal() else "chineseCounting", pattern)
    return None
