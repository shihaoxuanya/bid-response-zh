"""Inspect ordinary Word paragraphs and style or extend selected passages in a new copy."""
import argparse
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from docx import Document
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree as ET

from body_format import apply_profile, build_profile, properties, values_for
from body_style import explicit_properties
from new_output import display_text, normalize_padding, publish
from number_headings import field_paragraphs, require, serialize, xml


SPECIAL_STYLE = re.compile(r"^(?:toc|tableof(?:figures|authorities)|index|caption|title$|subtitle$|heading|list|"
                           r"bibliography|footnote|endnote|comment|header|footer|目录|目次|题注|图注|表注|"
                           r"索引|列表|页眉|页脚|脚注|尾注|批注|标题|副标题|表格)")
LABEL = re.compile(r"^(?:(?:图|表|附图|附表)\s*|(?:figure|table)\s+)"
                   r"(?:[A-Z][.．\-]?)?[\d一二三四五六七八九十]+(?:[.．\-–][\dA-Z]+)*", re.I)
FIGURE_VERB = re.compile(r"^(?:给出|列出|显示|展示|说明了|描述|呈现|记录了|可见|反映|表明|"
                         r"所示|所列|中|标出|对应|提供|列明|用于|概括|illustrates?\b|"
                         r"shows?\b|lists?\b|describes?\b|summari[sz]es?\b)", re.I)
MANUAL_LABEL = re.compile(r"^\s*(?:[（(][\d零〇一二三四五六七八九十]+[）)]|"
                          r"[\d零〇一二三四五六七八九十]+[、)]|\d{1,3}[.．](?:\s|(?=\D))|[•●▪])")
SHORT_HEADING = re.compile(r"^\s*(?:第[\d〇零一二三四五六七八九十百]+[章节篇]|"
                           r"\d{1,3}(?:[.．]\d{1,3})*[\s　]+)\S")
SIGNATURE = re.compile(r"^(?:投标人|供应商|法定代表人|委托代理人|授权代表|盖章|签字|签章|日期)\s*[：:（(]")
P_CHILDREN = {qn("w:" + k) for k in ("pPr", "r", "hyperlink", "bookmarkStart", "bookmarkEnd", "proofErr",
                                      "commentRangeStart", "commentRangeEnd")}
R_CHILDREN = {qn("w:" + k) for k in ("rPr", "t", "tab", "commentReference")}


def typed_indent(text, force=False):
    match = re.match(r"^[ \t\u3000]+", text)
    if match and (force or match[0] != " "):
        return match[0]
    return ""


def clear_typed_indent(p, prefix):
    remaining = prefix
    for node in p._p.xpath("./w:r/w:t | ./w:r/w:tab | ./w:hyperlink/w:r/w:t | ./w:hyperlink/w:r/w:tab"):
        if not remaining:
            break
        is_tab = node.tag == qn("w:tab")
        value = "\t" if is_tab else node.text or ""
        n = min(len(remaining), len(value))
        require(value[:n] == remaining[:n], "段首位置与显示文字不一致，请用原生应用检查")
        if is_tab:
            node.getparent().remove(node)
        else:
            node.text = value[n:]
            if node.text and (node.text[0].isspace() or node.text[-1].isspace()):
                node.set(qn("xml:space"), "preserve")
        remaining = remaining[n:]
    require(not remaining, "无法定位完整的手工缩进")


def exemplar_profile(document, p, no, notes, overrides, force_indent):
    prefix = typed_indent(p.text)
    if prefix and not force_indent:
        layers = [*properties(document.styles, p.style, "pPr")]
        if p._p.pPr is not None:
            layers.append(p._p.pPr)
        ind = values_for(layers, ("ind",)).get("ind", {})
        hanging = int(ind.get(qn("w:hangingChars"), ind.get(qn("w:hanging"), 0)))
        first = int(ind.get(qn("w:firstLineChars"), ind.get(qn("w:firstLine"), 0)))
        require(not hanging, f"基准段 {no} 同时含悬挂缩进和手工缩进，请换用正确的普通正文基准")
        if first > 0:
            notes[str(no)] = "采用基准段已有的段落首行缩进"
        elif set(prefix) == {"\u3000"}:
            # Read typography from a detached exemplar to avoid changing unselected source text.
            p = Paragraph(deepcopy(p._p), p._parent)
            indent = p._p.get_or_add_pPr().get_or_add_ind()
            indent.set(qn("w:firstLineChars"), str(100 * len(prefix)))
            notes[str(no)] = f"基准段首的 {len(prefix)} 个全角空格转换为样式中的首行字符缩进"
        else:
            raise ValueError(f"基准段 {no} 仅以制表符或普通空格缩进，请另选带段落缩进的基准，或先在副本中设置正确的首行缩进")
    return build_profile(document, p, overrides)


def paragraph_kind(p, fields):
    if p._p in fields:
        return "skip", "域或跨段域结果"
    if (any(el.tag not in P_CHILDREN for el in p._p)
            or any(el.tag != qn("w:r") for link in p._p.findall(qn("w:hyperlink")) for el in link)
            or any(el.tag not in R_CHILDREN for run in p._p.xpath("./w:r | ./w:hyperlink/w:r") for el in run)
            or any(el.tag.rsplit("}", 1)[-1].endswith("Change") for el in p._p.iter())
            or p._p.xpath(".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | ./w:pPr/w:sectPr")):
        return "skip", "含复杂对象、修订或分节属性"
    text = p.text.strip()
    if not text:
        return "skip", "空段落"
    style, seen, labels = p.style, set(), []
    props = list(p._p.findall(qn("w:pPr")))
    while style is not None:
        if style.style_id in seen:
            return "skip", "样式继承循环"
        seen.add(style.style_id)
        labels.extend(re.sub(r"[\s_\-]", "", n).lower() for n in (style.name or "", style.style_id))
        props.extend(style.element.findall(qn("w:pPr")))
        style = style.base_style
    label_start = LABEL.match(text)
    short_caption = (label_start and len(text) <= 80 and not re.search(r"[。！？；;]", text)
                     and not FIGURE_VERB.match(text[label_start.end():].lstrip()))
    if any(label.startswith(("toc", "目录", "目次", "caption", "题注", "图注", "表注", "tableoffigures"))
           for label in labels) or short_caption:
        return "skip", "目录或图表题注"
    outline = next((n for prop in props if (n := prop.find(qn("w:outlineLvl"))) is not None), None)
    if ((outline is not None and outline.get(qn("w:val")) in tuple(map(str, range(9))))
            or any(re.fullmatch(r"(?:heading|标题)[0-9一二三四五六七八九]+", label) for label in labels)):
        return "anchor_only", "原生标题仅可用作插入锚点"
    if (any(SPECIAL_STYLE.match(label) for label in labels)
            or any(prop.find(qn("w:numPr")) is not None for prop in props)
            or MANUAL_LABEL.match(text)
            or (len(text) <= 65 and SHORT_HEADING.match(text) and not re.search(r"[。！？；]", text))):
        return "skip", "专用样式、列表或疑似手打标题"
    if SIGNATURE.match(text) or re.search(r"_{3,}|＿{3,}", text):
        return "skip", "疑似表单填写区"
    return "body", None


def changes_for(document, plan, digest):
    require(isinstance(plan, dict) and plan.get("source_sha256") == digest, "原件指纹不符，请重新列出段落")
    groups = plan.get("groups")
    require(isinstance(groups, list) and groups, "需要非空的 groups 数组")
    paragraphs, fields = document.paragraphs, field_paragraphs(document)
    roles = {}

    def select(i, *, anchor=False):
        require(type(i) is int and 1 <= i <= len(paragraphs), f"无效的正文段落序号 {i}")
        if i not in roles:
            roles[i] = paragraph_kind(paragraphs[i - 1], fields)
        kind, reason = roles[i]
        require(kind == "body" or (anchor and kind == "anchor_only"), f"段落 {i} 不适用：{reason}")
        return paragraphs[i - 1]

    normalized, inserted, exemplars = {}, {}, []
    for gi, group in enumerate(groups):
        require(isinstance(group, dict), "每组须为对象")
        require(not set(group) - {"exemplar", "normalize", "insert_after", "body_format"}, "组内包含未知字段")
        ex = group.get("exemplar")
        select(ex)
        settings = group.get("body_format", {})
        overrides = explicit_properties(settings)
        exemplars.append((ex, overrides, "first_line_chars" in settings))
        targets, additions = group.get("normalize", []), group.get("insert_after", [])
        require(isinstance(targets, list) and isinstance(additions, list) and (targets or additions),
                "每组至少需要一项 normalize 或 insert_after")
        for no in targets:
            select(no)
            require(no not in normalized, f"重复指定普通段落 {no}")
            normalized[no] = gi
        for addition in additions:
            require(isinstance(addition, dict), "每个插入锚点须为对象")
            no, texts = addition.get("paragraph"), addition.get("texts")
            anchor = select(no, anchor=True)
            if "expected" in addition:
                require(anchor.text == addition["expected"], f"锚点 {no} 的文字与 expected 不同")
            require(no not in inserted, f"重复指定插入锚点 {no}，请合并该处的 texts")
            require(isinstance(texts, list) and texts and
                    all(isinstance(t, str) and t.strip() and not re.search(r"[\r\n\v\f]", t) for t in texts),
                    f"锚点 {no} 的 texts 须为非空单段文本数组")
            inserted[no] = gi, texts

    notes, cleared, inserted_with_indent = {}, [], 0
    profiles = [exemplar_profile(document, paragraphs[ex - 1], ex, notes, overrides, force_indent)
                for ex, overrides, force_indent in exemplars]
    for no, gi in normalized.items():
        p = paragraphs[no - 1]
        prefix = typed_indent(p.text, force=exemplars[gi][2])
        if prefix:
            clear_typed_indent(p, prefix)
            cleared.append(no)
        apply_profile(p, profiles[gi])
    for no, (gi, texts) in inserted.items():
        prior = paragraphs[no - 1]
        for text in texts:
            text = normalize_padding(text)
            require(text.strip(), f"锚点 {no} 的新增正文仅含排版占位")
            node = OxmlElement("w:p")
            prior._p.addnext(node)
            prior = Paragraph(node, prior._parent)
            prefix = typed_indent(text, force=exemplars[gi][2])
            prior.add_run(display_text(text[len(prefix):]))
            inserted_with_indent += bool(prefix)
            apply_profile(prior, profiles[gi])
    group_styles = [{"group": i + 1, "exemplar": ex, "style": profiles[i].name}
                    for i, (ex, _, _) in enumerate(exemplars)]
    by_exemplar = {}
    for row in group_styles:
        by_exemplar.setdefault(str(row["exemplar"]), set()).add(row["style"])
    return {"normalized": len(normalized), "inserted": sum(len(t) for _, t in inserted.values()),
            "styles": {ex: next(iter(names)) for ex, names in by_exemplar.items() if len(names) == 1},
            "group_styles": group_styles,
            "indent_adjustments": {"exemplars": notes, "normalized_paragraphs": cleared,
                                  "inserted_paragraphs": inserted_with_indent}}


def save_changes(package, document, output):
    styles = document.part.part_related_by(RT.STYLES)
    style_path = str(styles.partname).lstrip("/")
    changes = {"word/document.xml": document.part.blob, style_path: styles.blob}
    original = set(package.namelist())
    relpath = "word/_rels/document.xml.rels"
    relns = "http://schemas.openxmlformats.org/package/2006/relationships"
    root = (xml(package, relpath) if relpath in original else
            ET.Element(f"{{{relns}}}Relationships", nsmap={None: relns}))
    if not any(r.get("Type") == RT.STYLES for r in root):
        # A minimal DOCX may have no styles part until a new paragraph style is created.
        require(style_path not in original, "新增样式与原包孤立样式部件冲突，请在原生应用处理")
        rel = next(r for r in document.part.rels.values() if r.reltype == RT.STYLES)
        ET.SubElement(root, f"{{{relns}}}Relationship", Id=rel.rId, Type=RT.STYLES, Target=rel.target_ref)
        changes[relpath] = serialize(root)
        types = xml(package, "[Content_Types].xml")
        ET.SubElement(types, types.tag.replace("Types", "Override"), PartName=str(styles.partname),
                      ContentType=CT.WML_STYLES)
        changes["[Content_Types].xml"] = serialize(types)

    def save(path):
        with ZipFile(path, "w", compression=ZIP_DEFLATED) as dest:
            dest.comment = package.comment
            for entry in package.infolist():
                data = changes.pop(entry.filename, None)
                dest.writestr(entry, package.read(entry) if data is None else data)
            for name, data in changes.items():
                dest.writestr(name, data)
    publish(output, ".docx", save)


def execute(args):
    require(args.source.suffix.lower() == ".docx", "仅支持未加密的 DOCX")
    raw = args.source.read_bytes()
    digest = sha256(raw).hexdigest()
    with ZipFile(BytesIO(raw)) as package:
        names = package.namelist()
        require(len(names) == len(set(names)), "包内有重名部件")
        doc = Document(BytesIO(raw))
        require(str(doc.part.partname) == "/word/document.xml", "非标准主文路径请使用原生应用")
        if args.command in ("list", "inspect"):
            fields = field_paragraphs(doc)
            rows = []
            for i, p in enumerate(doc.paragraphs, 1):
                role, reason = paragraph_kind(p, fields)
                row = {"paragraph": i, "text": p.text, "style": p.style.name, "role": role, "reason": reason}
                if role == "body" and typed_indent(p.text):
                    row["typed_indent"] = typed_indent(p.text)
                rows.append(row)
            return {"source_sha256": digest, "paragraphs": rows}
        require(not any(n.lower().startswith("_xmlsignatures/") or n.lower().endswith("vbaproject.bin") for n in names)
                and b"digital-signature" not in package.read("[Content_Types].xml").lower(), "签名或含宏的文件请使用原生应用")
        for el in doc.settings.element.xpath("./w:documentProtection | ./w:writeProtection | ./w:trackRevisions"):
            key = "w:enforcement" if el.tag == qn("w:documentProtection") else "w:val"
            require(el.get(qn(key), "true").lower() in {"false", "0", "off"}, "文件受保护或处于修订模式")
        plan = json.loads(args.plan.read_text(encoding="utf-8-sig"))
        result = changes_for(doc, plan, digest)
        save_changes(package, doc, args.output)
        return {"output": str(args.output), **result}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="command", required=True)
    modes.add_parser("list", aliases=["inspect"], help="列出主文段落、类别和指纹").add_argument("source", type=Path)
    sub = modes.add_parser("apply", help="统一选中的正文，按锚点续写新副本")
    for name in ("source", "plan", "output"):
        sub.add_argument(name, type=Path)
    try:
        print(json.dumps(execute(parser.parse_args()), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, BadZipFile, ET.XMLSyntaxError) as err:
        parser.exit(2, str(err) + "\n")


if __name__ == "__main__":
    main()
