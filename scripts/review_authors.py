"""Write a DOCX copy whose revision, comment and document author is 作者."""
import argparse
from collections import Counter
from copy import copy
import json
from pathlib import Path
import shutil
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from lxml import etree as ET

from new_output import publish


AUTHOR = "作者"
WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
STRICT = "http://purl.oclc.org/ooxml/wordprocessingml/main"
MS_WORD = "http://schemas.microsoft.com/office/word/2010/wordml"
PEOPLE = "http://schemas.microsoft.com/office/word/2012/wordml"
CORE = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DUBLIN = "http://purl.org/dc/elements/1.1/"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
CORE_TYPE = "application/vnd.openxmlformats-package.core-properties+xml"
REVISIONS = {
    "ins", "del", "moveFrom", "moveTo", "moveFromRangeStart", "moveToRangeStart",
    "cellIns", "cellDel", "cellMerge", "numberingChange", "tblGridChange", "tblPrExChange",
    "conflictIns", "conflictDel", "customXmlInsRangeStart", "customXmlDelRangeStart",
    "customXmlMoveFromRangeStart", "customXmlMoveToRangeStart",
    "customXmlConflictInsertionRangeStart", "customXmlConflictDeletionRangeStart",
}


def parse(data):
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError("包含 DTD，无法安全处理此 DOCX")
    return root


def dump(root):
    return ET.tostring(root.getroottree(), encoding="UTF-8", xml_declaration=True,
                       standalone=True)


def normalize_story(root, counts):
    updated = False
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        tag = ET.QName(node)
        if tag.namespace not in (WORD, STRICT, MS_WORD):
            continue
        comment = tag.localname == "comment"
        if not (comment or tag.localname in REVISIONS or tag.localname.endswith("PrChange")):
            continue
        word_ns = tag.namespace if tag.namespace != MS_WORD else WORD
        key = ET.QName(word_ns, "author")
        counts["comments" if comment else "revisions"] += 1
        if node.get(key) != AUTHOR:
            node.set(key, AUTHOR)
            updated = True
        initials = ET.QName(word_ns, "initials")
        if comment and node.get(initials) not in (None, AUTHOR):
            node.set(initials, AUTHOR)
            updated = True
    return updated


def normalize_people(root, counts):
    changed = False
    has_plain_identity = False
    for person in root.findall(f"{{{PEOPLE}}}person"):
        counts["people"] += 1
        key = ET.QName(PEOPLE, "author")
        if person.get(key) != AUTHOR:
            person.set(key, AUTHOR)
            changed = True
        for contact in person.findall(f"{{{PEOPLE}}}presenceInfo"):
            person.remove(contact)
            counts["removed_presence_links"] += 1
            changed = True
        # Identical undecorated identities serve all comments and revisions.
        if len(person) == 0 and len(person.attrib) == 1 and not (person.text or "").strip():
            if has_plain_identity:
                root.remove(person)
                counts["merged_people"] += 1
                changed = True
            has_plain_identity = True
    return changed


def normalize_core(root):
    changed = False
    for tag in (f"{{{DUBLIN}}}creator", f"{{{CORE}}}lastModifiedBy"):
        field = root.find(tag)
        if field is None:
            field = ET.SubElement(root, tag)
        if field.text != AUTHOR:
            field.text = AUTHOR
            changed = True
    return changed


def add_core(package, types, updates):
    name = "docProps/core.xml"
    if name in package.namelist():
        raise ValueError("核心属性部件未正确登记")
    relationships = parse(package.read("_rels/.rels"))
    core_rel = REL + "/metadata/core-properties"
    if any(r.get("Type") == core_rel for r in relationships):
        raise ValueError("核心属性关系缺少有效部件")
    ids = {r.get("Id") for r in relationships}
    index = 1
    while f"rId{index}" in ids:
        index += 1
    ET.SubElement(relationships, f"{{{REL}}}Relationship",
                  Id=f"rId{index}", Type=core_rel, Target=name)
    ET.SubElement(types, f"{{{TYPES}}}Override", PartName="/" + name, ContentType=CORE_TYPE)
    root = ET.Element(f"{{{CORE}}}coreProperties", nsmap={"cp": CORE, "dc": DUBLIN})
    normalize_core(root)
    updates.update({name: dump(root), "_rels/.rels": dump(relationships),
                    "[Content_Types].xml": dump(types)})


def normalize(source, destination):
    if source.suffix.lower() != ".docx":
        raise ValueError("输入应为可读取的 .docx 文件")
    counts = Counter()
    with ZipFile(source) as package:
        names = set(package.namelist())
        if len(names) != len(package.infolist()):
            raise ValueError("DOCX 包含重名部件")
        types = parse(package.read("[Content_Types].xml"))
        updates = {}
        has_main = has_core = False
        for part in types.findall(f"{{{TYPES}}}Override"):
            name = part.get("PartName", "").lstrip("/")
            ctype = part.get("ContentType", "")
            if "digital-signature" in ctype or "macroEnabled" in ctype:
                raise ValueError("请提供未签名、无宏的可编辑 DOCX 副本")
            if (ctype.endswith("+xml") and "wordprocessingml." in ctype
                    or ctype == "application/vnd.ms-word.people+xml"):
                root = parse(package.read(name))
                if root.tag in (f"{{{WORD}}}document", f"{{{STRICT}}}document"):
                    has_main = True
                if root.tag == f"{{{PEOPLE}}}people":
                    changed = normalize_people(root, counts)
                else:
                    changed = normalize_story(root, counts)
            elif ctype == CORE_TYPE:
                root = parse(package.read(name))
                if root.tag != f"{{{CORE}}}coreProperties" or has_core:
                    raise ValueError("核心属性部件有误")
                has_core = True
                changed = normalize_core(root)
            else:
                continue
            if changed:
                updates[name] = dump(root)
        if not has_main:
            raise ValueError("未找到有效的 Word 正文")
        if not has_core:
            add_core(package, types, updates)

        def save(temp):
            with ZipFile(temp, "w", compression=ZIP_DEFLATED) as out:
                out.comment = package.comment
                for info in package.infolist():
                    if info.filename in updates:
                        out.writestr(copy(info), updates[info.filename])
                    else:
                        with package.open(info) as src, out.open(copy(info), "w") as dst:
                            shutil.copyfileobj(src, dst)
                for name in updates.keys() - names:
                    out.writestr(name, updates[name])
        publish(destination, ".docx", save)
    return {"output": str(destination), "counts": dict(counts), "changed_parts": sorted(updates)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="原 DOCX")
    parser.add_argument("output", type=Path, help="新 DOCX（不得覆盖已有文件）")
    args = parser.parse_args()
    try:
        result = normalize(args.source, args.output)
    except (OSError, KeyError, ValueError, BadZipFile, ET.XMLSyntaxError) as exc:
        parser.exit(2, f"{exc}\n")
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
