"""List body paragraphs or convert selected typed headings to an independent Word outline."""
import argparse
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from lxml import etree as ET

from new_output import publish
from word_outline import bind_outline, legacy_prefix


def require(ok, message):
    if not ok:
        raise ValueError(message)


def xml(zipfile, part):
    parser = ET.XMLParser(resolve_entities=False, no_network=True)
    root = ET.fromstring(zipfile.read(part), parser)
    require(not root.getroottree().docinfo.doctype, f"不支持含 DTD 的部件 {part}")
    return root


def serialize(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def field_paragraphs(document):
    """Mark direct body paragraphs that intersect a complex field spanning paragraphs."""
    depth = 0
    affected = set()
    for child in document.element.body:
        is_field = bool(depth)
        for marker in child.iter(qn("w:fldChar")):
            is_field = True
            kind = marker.get(qn("w:fldCharType"))
            if kind == "begin":
                depth += 1
            elif kind == "end":
                depth = max(0, depth - 1)
        if is_field:
            affected.add(child)
    return affected


def unsuitable(p, field_parts):
    if p._p in field_parts:
        return "包含域或位于跨段域中"
    if p._p.xpath("./w:pPr//w:numPr"):
        return "段落已有列表编号"
    seen = set()
    style = p.style
    while style is not None:
        if style.style_id in seen:
            return "段落样式的继承关系异常"
        seen.add(style.style_id)
        if style.element.xpath("./w:pPr/w:numPr"):
            return "段落样式已有列表编号"
        style = style.base_style
    if any(el.tag.rsplit("}", 1)[-1].endswith("Change") or el.tag in {
            qn("w:ins"), qn("w:del"), qn("w:moveFrom"), qn("w:moveTo")} for el in p._p.iter()):
        return "段落带有修订"
    if p._p.xpath("./w:pPr/w:sectPr"):
        return "段落带有分节属性"
    allowed = {qn("w:" + k) for k in ("pPr", "r", "bookmarkStart", "bookmarkEnd", "proofErr",
                                      "commentRangeStart", "commentRangeEnd")}
    run_items = {qn("w:" + k) for k in ("rPr", "t", "tab", "commentReference")}
    if any(el.tag not in allowed for el in p._p) or any(
            el.tag not in run_items for run in p._p.findall(qn("w:r")) for el in run):
        return "含域、链接、图形、控件或其他复杂内容"
    if not p.text.strip():
        return "空段落"
    return None


def remove_prefix(p, prefix):
    left = len(prefix)
    for node in p._p.xpath("./w:r/w:t | ./w:r/w:tab"):
        if not left:
            break
        if node.tag == qn("w:tab"):
            node.getparent().remove(node)
            left -= 1
        else:
            text = node.text or ""
            eaten = min(left, len(text))
            node.text = text[eaten:]
            if node.text and (node.text[0].isspace() or node.text[-1].isspace()):
                node.set(qn("xml:space"), "preserve")
            left -= eaten
    require(left == 0, "无法定位所选前缀")


NUMBER_PREFIX = re.compile(r"[ \t\u3000]*(?:第[零〇一二两三四五六七八九十百千万\d]+[章节篇部卷]|"
                           r"[（(]?[零〇一二两三四五六七八九十百千万\d]+(?:[.．][\d]+)*[.．、）)]?)[ \t\u3000]*")


def convert(document, plan, digest):
    require(isinstance(plan, dict) and plan.get("source_sha256") == digest, "来源已改变，请重新列出段落并核对清单")
    edits = plan.get("headings")
    require(isinstance(edits, list) and edits, "headings 应为非空数组")
    offset, start = plan.get("outline_offset", 0), plan.get("start", 1)
    require(type(offset) is int and 0 <= offset < 9, "outline_offset 应为 0 至 8")
    require(type(start) is int and 1 <= start <= 32767, "start 应为 1 至 32767")
    fields, paragraphs = field_paragraphs(document), document.paragraphs
    previous_no = previous_level = 0
    bases, formats, selected = {}, {}, []
    for item in edits:
        require(isinstance(item, dict), "标题条目应为对象")
        i, level = item.get("paragraph"), item.get("level")
        require(type(i) is int and previous_no < i <= len(paragraphs), "段落号须有效、按文档顺序且无重复")
        require(type(level) is int and 1 <= level <= previous_level + 1 and level + offset <= 9,
                f"段落 {i} 的级别无效或存在跳级")
        p = paragraphs[i - 1]
        expected, prefix = item.get("expected"), item.get("prefix")
        require(isinstance(expected, str) and p.text == expected, f"段落 {i} 与 expected 不符")
        reason = unsuitable(p, fields)
        require(not reason, f"段落 {i} 不适合迁移：{reason}")
        require(isinstance(prefix, str) and expected.startswith(prefix), f"段落 {i} 前缀不匹配")
        title = expected[len(prefix):]
        require(title.strip() and (not prefix or not title[0].isspace()), f"段落 {i} 请将编号后的分隔空格列入 prefix")
        parsed = legacy_prefix(expected, level)
        if prefix:
            require(NUMBER_PREFIX.fullmatch(prefix), f"段落 {i} 的 prefix 应仅包含手打编号和分隔符")
            require(not (prefix[-1].isdecimal() and (title[0].isdecimal() or re.match(r'^[.．]\d', title))),
                    f"段落 {i} 的 prefix 截断了手打编号")
            if parsed:
                require(parsed[1] == title, f"段落 {i} 的 prefix 未包含完整手打编号")
                old_format = formats.setdefault(level - 1, parsed[2])
                require(old_format == parsed[2], f"第 {level} 级编号形式不一致，请分组核对")
        else:
            require(not parsed, f"段落 {i} 仍有手打编号，请给出 prefix")
        old_base = bases.setdefault(level, p.style)
        require(old_base.style_id == p.style.style_id, f"第 {level} 级混用了不同段落样式，请分组核对")
        selected.append((p, prefix, level))
        previous_no, previous_level = i, level

    group = 1
    while any(f"投标方案{group}标题{k}" in document.styles for k in bases):
        group += 1
    styles = []
    for level, base in sorted(bases.items()):
        style = document.styles.add_style(f"投标方案{group}标题{level}", WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = base
        style.next_paragraph_style = document.styles.default(WD_STYLE_TYPE.PARAGRAPH)
        style.quick_style = True
        styles.append(style)
    bind_outline(document, styles, [start] + [1] * (len(styles) - 1), formats=formats)
    for level, style in enumerate(styles):
        style.element.find(qn("w:pPr")).find(qn("w:outlineLvl")).set(qn("w:val"), str(offset + level))
    for p, prefix, level in selected:
        remove_prefix(p, prefix)
        p.style = styles[level - 1]
        outline = p._p.pPr.find(qn("w:outlineLvl"))
        if outline is not None:
            p._p.pPr.remove(outline)
    return [style.name for style in styles]


def patched_parts(package, document):
    # Rewrite only the changed parts; keep original image, comment and unrelated
    # relationship payloads instead of reserializing the entire python-docx graph.
    styles = document.part.part_related_by(RT.STYLES)
    numbering = document.part.part_related_by(RT.NUMBERING)
    changes = {str(p.partname).lstrip("/"): p.blob for p in (document.part, styles, numbering)}
    rels = xml(package, "word/_rels/document.xml.rels")
    if not any(n.get("Type") == RT.NUMBERING for n in rels):
        partname = str(numbering.partname).lstrip("/")
        require(partname not in package.namelist(), "新增编号部件与包内原有数据冲突")
        rel = next(r for r in document.part.rels.values() if r.reltype == RT.NUMBERING)
        ET.SubElement(rels, rels.tag.replace("Relationships", "Relationship"),
                      Id=rel.rId, Type=RT.NUMBERING, Target=rel.target_ref)
        changes["word/_rels/document.xml.rels"] = serialize(rels)
        types = xml(package, "[Content_Types].xml")
        ET.SubElement(types, types.tag.replace("Types", "Override"),
                      PartName=str(numbering.partname), ContentType=CT.WML_NUMBERING)
        changes["[Content_Types].xml"] = serialize(types)
    return changes


def execute(args):
    require(args.source.suffix.lower() == ".docx", "仅支持未加密的 .docx")
    raw = args.source.read_bytes()
    digest = sha256(raw).hexdigest()
    with ZipFile(BytesIO(raw)) as package:
        names = package.namelist()
        require(len(names) == len(set(names)), "包内有重名部件")
        document = Document(BytesIO(raw))
        require(str(document.part.partname) == "/word/document.xml", "请在原生应用处理此非标准正文路径")
        if args.command == "list":
            fields = field_paragraphs(document)
            return {"source_sha256": digest, "paragraphs": [
                {"paragraph": i, "text": p.text, "style": p.style.name, "skip_reason": unsuitable(p, fields)}
                for i, p in enumerate(document.paragraphs, 1)]}
        require(not any(n.lower().startswith("_xmlsignatures/") or n.lower().endswith("vbaproject.bin") for n in names)
                and b"digital-signature" not in package.read("[Content_Types].xml").lower(), "签名或含宏的文件请使用原生应用")
        settings = document.settings.element
        for item in settings.xpath("./w:documentProtection | ./w:writeProtection | ./w:trackRevisions"):
            key = "w:enforcement" if item.tag == qn("w:documentProtection") else "w:val"
            require(item.get(qn(key), "true").lower() in {"false", "0", "off"},
                    "文件受保护或已开启修订，请在原生应用内处理")
        plan = json.loads(args.plan.read_text(encoding="utf-8-sig"))
        styles = convert(document, plan, digest)
        changes = patched_parts(package, document)
        def save(path):
            with ZipFile(path, "w", compression=ZIP_DEFLATED) as dest:
                dest.comment = package.comment
                for entry in package.infolist():
                    data = changes.pop(entry.filename, None)
                    dest.writestr(entry, package.read(entry) if data is None else data)
                for name, data in changes.items():
                    dest.writestr(name, data)
        publish(args.output, ".docx", save)
        return {"output": str(args.output), "headings": len(plan["headings"]), "styles": styles}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="command", required=True)
    modes.add_parser("list", help="列出主文段落和来源指纹").add_argument("source", type=Path)
    apply = modes.add_parser("apply", help="按清单在副本中转换标题")
    for name in ("source", "plan", "output"):
        apply.add_argument(name, type=Path)
    try:
        print(json.dumps(execute(parser.parse_args()), ensure_ascii=False, indent=2))
    except (OSError, BadZipFile, ValueError, KeyError, ET.XMLSyntaxError) as err:
        parser.exit(2, str(err) + "\n")


if __name__ == "__main__":
    main()
