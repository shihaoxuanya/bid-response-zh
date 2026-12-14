"""Check one deliverable against explicit rules for this lot, round and volume."""
import argparse
from copy import copy
import json
from pathlib import Path
import shutil
import unicodedata
from urllib.parse import unquote
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET

from new_output import publish
from review_authors import CORE, CORE_TYPE, DUBLIN, MS_WORD, REVISIONS, STRICT, WORD, dump, parse


FORBIDDEN = {
    "author": "作者或最后修改人", "metadata": "文档属性", "comments": "批注",
    "revisions": "修订记录", "hidden": "隐藏文字", "headers": "页眉", "footers": "页脚",
    "bookmarks": "书签", "links": "超链接", "attachments": "内嵌附件",
}
ARRAYS = {"forbidden_terms", "forbid", "extensions", "manual_checks"}
CORE_AUTHORS = {f"{{{DUBLIN}}}creator", f"{{{CORE}}}lastModifiedBy"}


def normalized(text):
    return "".join(unicodedata.normalize("NFKC", text).casefold().split())


def validate(rules):
    if not isinstance(rules, dict) or not rules:
        raise ValueError("请提供对应分册的规则对象")
    unknown = rules.keys() - ARRAYS - {"max_bytes", "max_pages", "filename"}
    if unknown:
        raise ValueError("未知规则字段 " + ", ".join(sorted(unknown)))
    for key in ARRAYS:
        values = rules.get(key, [])
        if not isinstance(values, list) or any(not isinstance(v, str) or not v.strip() for v in values):
            raise ValueError(f"{key} 应为非空字符串组成的数组")
    for key in ("max_bytes", "max_pages"):
        if key in rules and (type(rules[key]) is not int or rules[key] < 1):
            raise ValueError(f"{key} 应为正整数")
    if "filename" in rules and (not isinstance(rules["filename"], str) or not rules["filename"].strip()):
        raise ValueError("filename 应为文件名")
    if any(not ext.startswith(".") for ext in rules.get("extensions", [])):
        raise ValueError("extensions 中的后缀须含点")
    if set(rules.get("forbid", [])) - FORBIDDEN.keys():
        raise ValueError("未知禁止项，请核对 forbid")
    if not any(rules.values()):
        raise ValueError("未指定任何适用规则")


def word_document(package):
    names = set(package.namelist())
    if not {"word/document.xml", "[Content_Types].xml"} <= names or len(names) != len(package.infolist()):
        raise ValueError("DOCX 缺少正文或存在重复部件")
    if package.testzip():
        raise ValueError("DOCX 部件校验失败，请检查原件")
    document = parse(package.read("word/document.xml"))
    tag = ET.QName(document)
    if tag.namespace not in (WORD, STRICT) or tag.localname != "document" or document.find(f"{{{tag.namespace}}}body") is None:
        raise ValueError("文件缺少可读的 Word 正文")
    return document


def anonymous_copy(source, target):
    """Strip only the two core author fields. Never discard review history or content."""
    if source.suffix.lower() != ".docx":
        raise ValueError("匿名副本仅支持未签署的 DOCX")
    with ZipFile(source) as package:
        word_document(package)
        types = parse(package.read("[Content_Types].xml"))
        changes = {}
        for part in types:
            kind = part.get("ContentType", "")
            if "digital-signature" in kind or "macroEnabled" in kind:
                raise ValueError("请使用签署前的无宏工作副本")
            if kind != CORE_TYPE:
                continue
            name = part.get("PartName", "").lstrip("/")
            core = parse(package.read(name))
            for node in list(core):
                if node.tag in CORE_AUTHORS:
                    core.remove(node)
            changes[name] = dump(core)
        if any(name.lower().startswith("_xmlsignatures/") for name in package.namelist()):
            raise ValueError("请使用签署前的工作副本")

        def save(temp):
            with ZipFile(temp, "w") as output:
                output.comment = package.comment
                for entry in package.infolist():
                    if entry.filename in changes:
                        output.writestr(copy(entry), changes[entry.filename])
                    else:
                        with package.open(entry) as src, output.open(copy(entry), "w") as dst:
                            shutil.copyfileobj(src, dst)

        publish(target, ".docx", save)


class Audit:
    def __init__(self, rules):
        validate(rules)
        self.rules = rules
        self.bans = set(rules.get("forbid", []))
        self.terms = [normalized(term) for term in rules.get("forbidden_terms", [])]
        self.findings = {}
        self.manual = []

    def flag(self, at, message, level="blocker"):
        self.findings[at, message] = {"level": level, "at": at, "message": message}

    def pending(self, at, message):
        if message not in self.manual:
            self.manual.append(message)
        self.flag(at, message, "pending")

    def prohibited(self, at, kind):
        if kind in self.bans:
            self.flag(at, "本册禁止出现" + FORBIDDEN[kind])

    def search(self, at, text):
        if self.terms and text:
            candidate = normalized(unquote(text))
            for number, term in enumerate(self.terms, 1):
                if term in candidate:
                    self.flag(at, f"命中本册禁用词清单第 {number} 项，请核对原处")

    def word_part(self, name, root):
        # Read a whole paragraph so styling boundaries cannot hide a split name.
        for i, paragraph in enumerate(root.xpath("//*[local-name()='p']"), 1):
            self.search(f"{name} 段落 {i}", "".join(paragraph.itertext()))
        for node in root.iter():
            if not isinstance(node.tag, str):
                continue
            tag = ET.QName(node)
            key = tag.localname
            for attr, value in node.attrib.items():
                label = ET.QName(attr).localname
                self.search(f"{name} {key}@{label}", value)
                if label in ("author", "initials", "userId") and value.strip():
                    self.prohibited(name, "author")
            if node.text and key not in ("t", "delText", "instrText"):
                self.search(f"{name} {key}", node.text)
            if node.tag in CORE_AUTHORS and (node.text or "").strip():
                self.prohibited(name, "author")
            if name.startswith("docProps/") and (node.text or "").strip():
                if name != "docProps/app.xml" or key in ("Company", "Manager", "Template"):
                    self.prohibited(name, "metadata")
            if key == "Relationship" and node.get("Type", "").endswith("/hyperlink"):
                self.prohibited(name, "links")
            if tag.namespace not in (WORD, STRICT, MS_WORD):
                continue
            kind = {"comment": "comments", "bookmarkStart": "bookmarks", "hyperlink": "links",
                    "hdr": "headers", "ftr": "footers", "object": "attachments"}.get(key)
            if kind:
                self.prohibited(name, kind)
            if key in REVISIONS or key.endswith("PrChange"):
                self.prohibited(name, "revisions")
            if key in ("instrText", "fldSimple") and "HYPERLINK" in (
                    node.text or node.get(f"{{{tag.namespace}}}instr", "")).upper():
                self.prohibited(name, "links")
            if key in ("vanish", "webHidden", "specVanish") and "hidden" in self.bans:
                if node.get(f"{{{tag.namespace}}}val", "1").lower() in ("off", "false", "0"):
                    continue
                if name.startswith("word/styles"):
                    self.pending(name, "样式中有隐藏设置，请核实实际使用范围")
                else:
                    self.prohibited(name, "hidden")

    def word(self, path):
        with ZipFile(path) as package:
            document = word_document(package)
            for name in sorted(package.namelist()):
                self.search("包内部件名称", name)
                if name.startswith("word/media/") and self.terms:
                    self.pending(name, "查看原图并核对图内文字、标识、印章及图形属性")
                elif name.startswith("word/embeddings/") and (self.terms or self.bans):
                    self.prohibited(name, "attachments")
                    self.pending(name, "逐件打开嵌入材料并检查文件名和内部内容")
                elif name.endswith((".rels", ".xml", ".vml")):
                    root = document if name == "word/document.xml" else parse(package.read(name))
                    if self.terms or self.bans:
                        self.word_part(name, root)

    def pdf(self, path):
        from pypdf import PdfReader

        doc = PdfReader(path)
        if doc.is_encrypted:
            self.pending("PDF", "加密 PDF 需在授权环境核验签章前的可读副本")
            return
        if not len(doc.pages):
            self.flag("PDF", "未找到可读页面")
        if "max_pages" in self.rules and len(doc.pages) > self.rules["max_pages"]:
            self.flag("PDF", f"全文件共 {len(doc.pages)} 页，超出规定页数")
        if not (self.terms or self.bans):
            return
        for key, value in (doc.metadata or {}).items():
            self.search("PDF 属性", str(value))
            if str(value).strip():
                self.prohibited("PDF 属性", "metadata")
                if key == "/Author":
                    self.prohibited("PDF 属性", "author")
        for i, page in enumerate(doc.pages, 1):
            at = f"PDF 第 {i} 页"
            self.search(at, page.extract_text())
            for ref in page.get("/Annots", []):
                annotation = ref.get_object()
                self.search(at + " 批注或链接", str(annotation))
                subtype = annotation.get("/Subtype")
                if subtype == "/Link":
                    self.prohibited(at, "links")
                elif subtype == "/FileAttachment":
                    self.prohibited(at, "attachments")
                elif subtype in ("/Text", "/FreeText", "/Highlight", "/Popup"):
                    self.prohibited(at, "comments")
        if self.terms:
            self.pending("PDF", "逐页查看图像和扩展属性，核实链接、书签、隐藏层及附件中的禁用词")
        if self.bans:
            items = "、".join(FORBIDDEN[key] for key in sorted(self.bans))
            self.pending("PDF", "在 PDF 原生工具中复核相关对象及扩展属性，检查范围为" + items)

    def check(self, path):
        suffix = path.suffix.lower()
        size = path.stat().st_size
        if not size:
            raise ValueError("待核验文件为空")
        self.search("文件名", path.name)
        if "filename" in self.rules and path.name != self.rules["filename"]:
            self.flag("文件名", "与本册指定名称不符")
        if "extensions" in self.rules and suffix not in [s.lower() for s in self.rules["extensions"]]:
            self.flag("文件格式", "后缀不在本册允许范围内")
        if "max_bytes" in self.rules and size > self.rules["max_bytes"]:
            self.flag("文件大小", f"本文件共 {size} 字节，超出本册上限")
        if suffix == ".docx":
            self.word(path)
        elif suffix == ".pdf":
            try:
                self.pdf(path)
            except Exception as exc:
                self.pending("PDF", f"PDF 自动核验未完成，请回读原件及属性（{type(exc).__name__}）")
        elif self.bans or self.terms:
            self.pending("文件内容", "当前格式只核对外部文件信息，须用指定软件检查内容与属性")
        if "max_pages" in self.rules and suffix != ".pdf":
            self.pending("页数", f"按本册计页口径在最终版核对 {self.rules['max_pages']} 页上限")
        for item in self.rules.get("manual_checks", []):
            self.pending("人工核验", item)
        return {"file": path.name, "bytes": size, "checked": sorted(self.rules),
                "findings": list(self.findings.values()), "manual_checks": self.manual}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--rules", type=Path, required=True)
    parser.add_argument("--anonymous-copy", type=Path, help="仅清除 DOCX 核心作者和最后修改人，检查新副本")
    args = parser.parse_args()
    try:
        audit = Audit(json.loads(args.rules.read_text(encoding="utf-8-sig")))
        if args.anonymous_copy:
            if "author" not in audit.bans:
                raise ValueError("副本去作者操作需要本册明确禁止 author")
            anonymous_copy(args.file, args.anonymous_copy)
        result = audit.check(args.anonymous_copy or args.file)
    except (OSError, BadZipFile, KeyError, ValueError, ET.XMLSyntaxError, RuntimeError) as exc:
        parser.exit(2, f"{exc}\n")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return int(bool(result["findings"]))


if __name__ == "__main__":
    raise SystemExit(main())
