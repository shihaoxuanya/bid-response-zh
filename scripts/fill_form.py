"""Fill explicitly mapped OOXML form cells without round-tripping the rest of the package."""
import argparse
import copy
import hashlib
import json
import os
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
from decimal import Decimal
from pathlib import Path

from lxml import etree as ET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
WQ, SQ = "{%s}" % W, "{%s}" % S


class FormError(ValueError):
    pass


def require(condition, message):
    if not condition:
        raise FormError(message)


def read_xml(package, name):
    parser = ET.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False)
    tree = ET.fromstring(package.read(name), parser=parser).getroottree()
    require(not tree.docinfo.doctype, f"{name} 包含 DTD，请使用原应用处理")
    return tree


def marker(value):
    return (not value.strip() or bool(re.fullmatch(
        r"(?:[_＿]{2,}|\{\{[^{}\r\n]{1,80}\}\}|〖待填[^〖〗\r\n]{0,80}〗|【待填[^【】\r\n]{0,80}】)",
        value.strip())))


def plain(value):
    require(isinstance(value, str) and value.strip(), "填入文字须为非空字符串")
    require(not any(ord(c) < 32 for c in value), "此工具仅支持无制表符、无换行的单行值")
    return value


def add_text(node, value):
    node.text = value
    if value != value.strip():
        node.set(SPACE, "preserve")


def word_slot(cell):
    """Only permit a plain cell where inserting a text node cannot erase other content."""
    tcpr = cell.find(WQ + "tcPr")
    if tcpr is not None:
        for tag in ("vMerge", "hMerge"):
            merge = tcpr.find(WQ + tag)
            if merge is not None and merge.get(WQ + "val") != "restart":
                return None
        if any(tcpr.find(WQ + tag) is not None for tag in ("cellDel", "cellIns", "cellMerge")):
            return None
    if any(item.tag not in (WQ + "tcPr", WQ + "p") for item in cell):
        return None
    paragraphs = cell.findall(WQ + "p")
    if len(paragraphs) != 1:
        return None
    paragraph = paragraphs[0]
    if any(item.tag not in (WQ + "pPr", WQ + "r") for item in paragraph):
        return None
    runs = paragraph.findall(WQ + "r")
    if len(runs) > 1:
        return None
    if not runs:
        return "", paragraph, None, None
    run = runs[0]
    if any(item.tag not in (WQ + "rPr", WQ + "t") for item in run):
        return None
    if run.find(f"{WQ}rPr/{WQ}vanish") is not None:
        return None
    texts = run.findall(WQ + "t")
    if len(texts) > 1:
        return None
    text = texts[0] if texts else None
    return ((text.text or "") if text is not None else ""), paragraph, run, text


class WordForm:
    keys = ("table", "row", "cell")

    def __init__(self, package):
        name = "word/document.xml"
        self.parts = {name: read_xml(package, name)}
        self.name = name
        root = self.parts[name].getroot()
        require(root.tag == WQ + "document", "仅支持常规 OOXML Word 文档")
        if "word/settings.xml" in package.namelist():
            setting = read_xml(package, "word/settings.xml").find(WQ + "documentProtection")
            require(setting is None or setting.get(WQ + "enforcement") in ("0", "false", "off"),
                    "Word 原表启用文档保护，请在允许的原生填报界面处理")
        body = root.find(WQ + "body")
        require(body is not None, "文档缺少正文")
        self.slots = {}
        for ti, table in enumerate(body.findall(WQ + "tbl"), 1):
            for ri, row in enumerate(table.findall(WQ + "tr"), 1):
                for ci, cell in enumerate(row.findall(WQ + "tc"), 1):
                    slot = word_slot(cell)
                    if slot is not None and marker(slot[0]):
                        self.slots[ti, ri, ci] = slot

    def set(self, key, expected, value):
        require(all(type(number) is int and number > 0 for number in key), "Word 地址必须为正整数")
        require(key in self.slots, f"{key} 不属于可安全回填的简单 Word 空格或占位格")
        previous, paragraph, run, node = self.slots[key]
        require(previous == expected, f"{key} 原值不匹配")
        value = plain(value)
        if run is None:
            run = ET.SubElement(paragraph, WQ + "r")
        if node is None:
            node = ET.SubElement(run, WQ + "t")
        add_text(node, value)
        return self.name


def rels(package, source):
    base, filename = posixpath.split(source)
    path = posixpath.join(base, "_rels", filename + ".rels")
    result = {}
    if path in package.namelist():
        for rel in read_xml(package, path).getroot():
            if rel.tag != "{%s}Relationship" % P or rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            path = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
            result[rel.get("Id")] = (rel.get("Type", ""), path)
    return result


def coords(address):
    match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]{0,6})", address.replace("$", ""))
    require(match, f"不支持的 Excel 地址 {address}")
    col = 0
    for char in match[1]:
        col = col * 26 + ord(char) - 64
    row = int(match[2])
    require(col <= 16384 and row <= 1048576, f"Excel 地址超出范围 {address}")
    return row, col


def region(ref):
    cells = ref.split(":")
    require(1 <= len(cells) <= 2, f"不支持的范围 {ref}")
    return (*coords(cells[0]), *coords(cells[-1]))


def in_region(point, bounds):
    r, c = point
    r1, c1, r2, c2 = bounds
    return r1 <= r <= r2 and c1 <= c <= c2


def shared_values(package, relationships):
    paths = [path for typ, path in relationships.values() if typ == R + "/sharedStrings"]
    if not paths:
        return []
    root = read_xml(package, paths[0]).getroot()
    return [item.findtext(SQ + "t", "") if len(item) == 1 and item[0].tag == SQ + "t"
            else None for item in root.findall(SQ + "si")]


def simple_value(cell, strings):
    if any(item.tag not in (SQ + "is", SQ + "v") for item in cell):
        return None
    if set(cell.attrib) - {"r", "s", "t"}:
        return None
    kind = cell.get("t", "n")
    raw = cell.findtext(SQ + "v", "")
    if kind == "inlineStr":
        item = cell.find(SQ + "is")
        if item is None or not len(item):
            return ""
        if len(item) == 1 and item[0].tag == SQ + "t":
            return item[0].text or ""
    if kind == "s" and raw.isdigit() and int(raw) < len(strings):
        return strings[int(raw)]
    if kind in ("n", "str") and not raw:
        return ""
    return None


def blocked_ranges(package, part, root):
    # A formula's range can cover cells that do not themselves contain <f>.
    blocked = [region(f.get("ref")) for f in root.iter(SQ + "f") if f.get("ref")]
    for tag, attr in (("dataValidation", "sqref"), ("hyperlink", "ref"),
                      ("protectedRange", "sqref"), ("autoFilter", "ref")):
        for node in root.iter(SQ + tag):
            blocked.extend(region(ref) for ref in node.get(attr, "").split())
    for typ, path in rels(package, part).values():
        if typ in (R + "/table", R + "/pivotTable"):
            obj = read_xml(package, path).getroot()
            reference = obj.get("ref") if typ.endswith("/table") else obj.find(SQ + "location").get("ref")
            blocked.append(region(reference))
    return blocked


class ExcelForm:
    keys = ("sheet", "cell")

    def __init__(self, package):
        bookname = "xl/workbook.xml"
        book = read_xml(package, bookname).getroot()
        require(book.tag == SQ + "workbook", "仅支持常规 OOXML Excel 工作簿")
        protection = book.find(SQ + "workbookProtection")
        require(protection is None or not protection.attrib, "工作簿受到保护，请使用 Excel 原生填报界面")
        self.parts, self.slots = {}, {}
        self.skipped = []
        relationships = rels(package, bookname)
        strings = shared_values(package, relationships)
        for sheet in book.findall(f"{SQ}sheets/{SQ}sheet"):
            title = sheet.get("name")
            rid = sheet.get("{%s}id" % R)
            typ, part = relationships.get(rid, ("", ""))
            if typ != R + "/worksheet" or sheet.get("state", "visible") != "visible":
                self.skipped.append(title)
                continue
            tree = read_xml(package, part)
            root = tree.getroot()
            # Extension validation rules, dynamic arrays and other feature extensions
            # have no generic semantics here. Prefer a native workbook editor.
            if root.find(SQ + "sheetProtection") is not None or root.find(SQ + "extLst") is not None:
                self.skipped.append(title)
                continue
            self.parts[part] = tree
            blocked = blocked_ranges(package, part, root)
            hidden_cols = [(int(col.get("min")), int(col.get("max")))
                           for col in root.findall(f"{SQ}cols/{SQ}col")
                           if col.get("hidden") in ("1", "true")]
            merges = [region(m.get("ref")) for m in root.iter(SQ + "mergeCell")]
            for row in root.findall(f"{SQ}sheetData/{SQ}row"):
                if row.get("hidden") in ("1", "true"):
                    continue
                for cell in row.findall(SQ + "c"):
                    address = cell.get("r")
                    value = simple_value(cell, strings)
                    if value is None or not marker(value):
                        continue
                    point = coords(address)
                    if any(lo <= point[1] <= hi for lo, hi in hidden_cols):
                        continue
                    if any(in_region(point, r) for r in blocked):
                        continue
                    if any(in_region(point, r) and point != r[:2] for r in merges):
                        continue
                    self.slots[title, address] = (value, cell, part)

    def set(self, key, expected, value):
        require(key in self.slots, f"{key} 不是可回填 Excel 单元格，可能是公式、固定值、受保护区域或未实例化的空格")
        previous, cell, part = self.slots[key]
        require(previous == expected, f"{key} 原值不匹配")
        numeric = type(value) in (int, Decimal)
        if numeric:
            number = Decimal(value)
            digits = "".join(map(str, number.as_tuple().digits)).rstrip("0")
            require(number.is_finite() and len(digits) <= 15
                    and (number.is_zero() or -307 <= number.adjusted() <= 307),
                    f"{key} 数字超出此工具支持的 Excel 精度，请把标识符作为文本处理")
            output = str(number)
        else:
            output = plain(value)
            require(len(output.encode("utf-16-le")) // 2 <= 32767, f"{key} 文字过长")
        for child in list(cell):
            cell.remove(child)
        if numeric:
            cell.set("t", "n")
            ET.SubElement(cell, SQ + "v").text = output
        else:
            cell.set("t", "inlineStr")
            add_text(ET.SubElement(ET.SubElement(cell, SQ + "is"), SQ + "t"), output)
        return part


def exact_keys(data, keys, name):
    require(isinstance(data, dict) and set(data) == set(keys), f"{name} 需要字段 {', '.join(keys)}")


def apply_plan(form, plan, digest):
    exact_keys(plan, ("source_sha256", "edits"), "回填清单")
    require(plan["source_sha256"] == digest, "回填清单与原文件的 SHA-256 不一致，请重新定位和复核")
    edits = plan["edits"]
    require(isinstance(edits, list) and edits, "edits 必须是非空数组")
    touched, unique = set(), set()
    for edit in edits:
        exact_keys(edit, (*form.keys, "basis", "expect", "value"), "每项回填")
        plain(edit["basis"])
        require(isinstance(edit["expect"], str), "expect 必须写出原始字符串（可为空）")
        key = tuple(edit[k] for k in form.keys)
        require(all(type(k) in (int, str) for k in key), "无效单元格地址")
        require(key not in unique, f"清单重复指定 {key}")
        unique.add(key)
        touched.add(form.set(key, edit["expect"], edit["value"]))
    return touched


def write_result(package, form, touched, target):
    require(not target.exists(), "输出已存在，请使用新的文件名")
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".tmp", delete=False) as tmp:
        staging = Path(tmp.name)
    try:
        with zipfile.ZipFile(staging, "w") as result:
            result.comment = package.comment
            for info in package.infolist():
                with result.open(copy.copy(info), "w") as dest:
                    if info.filename in touched:
                        tree = form.parts[info.filename]
                        data = ET.tostring(tree, encoding="UTF-8", xml_declaration=True,
                                           standalone=tree.docinfo.standalone)
                        dest.write(data)
                    else:
                        with package.open(info) as source:
                            shutil.copyfileobj(source, dest)
        with zipfile.ZipFile(staging) as result:
            require(result.testzip() is None, "输出 ZIP 完整性检查失败")
        if os.name == "nt":
            os.rename(staging, target)  # Windows fails if another process created target.
        else:
            os.link(staging, target)  # Atomic no-clobber publication on POSIX.
    finally:
        staging.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="mode", required=True)
    inspect = sub.add_parser("inspect", help="列出简单候选位置与来源指纹")
    inspect.add_argument("template", type=Path)
    inspect.add_argument("--limit", type=int, default=80)
    fill = sub.add_parser("fill", help="按清单生成新副本")
    fill.add_argument("template", type=Path)
    fill.add_argument("plan", type=Path)
    fill.add_argument("output", type=Path)
    opts = parser.parse_args()
    template = opts.template.resolve(strict=True)
    suffix = template.suffix.lower()
    require(suffix in (".docx", ".xlsx"), "输入须为未加密的 .docx 或 .xlsx")
    with template.open("rb") as raw:
        hasher = hashlib.sha256()
        for block in iter(lambda: raw.read(1 << 20), b""):
            hasher.update(block)
        digest = hasher.hexdigest()
        raw.seek(0)
        with zipfile.ZipFile(raw) as package:
            names = package.namelist()
            require(len(names) == len(set(names)), "包内存在重复部件名称")
            types = read_xml(package, "[Content_Types].xml").getroot()
            require(not any("digital-signature" in n.get("ContentType", "").lower() for n in types),
                    "含数字签名的原件请通过原生应用处理")
            require(not any(n.lower().startswith("_xmlsignatures/")
                            or n.lower().endswith("vbaproject.bin") for n in names),
                    "签名或含宏的原件请通过原生应用处理")
            form = WordForm(package) if suffix == ".docx" else ExcelForm(package)
            if opts.mode == "inspect":
                require(opts.limit >= 0, "--limit 必须非负")
                records = [dict(zip(form.keys, key), expect=entry[0])
                           for key, entry in list(form.slots.items())[:opts.limit]]
                return {"source_sha256": digest, "candidate_count": len(form.slots),
                        "candidates": records, "skipped_sheets": getattr(form, "skipped", [])}
            target = opts.output.resolve()
            require(target != template and target.suffix.lower() == suffix,
                    "请给不同于原件且扩展名相同的输出路径")
            require(not target.exists(), "输出已存在，请使用新的文件名")
            plan = json.loads(opts.plan.read_text(encoding="utf-8-sig"), parse_float=Decimal)
            touched = apply_plan(form, plan, digest)
            write_result(package, form, touched, target)
            return {"output": str(target), "filled_cells": len(plan["edits"]),
                    "changed_parts": sorted(touched), "formula_recalculation_performed": False}


if __name__ == "__main__":
    try:
        print(json.dumps(main(), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError, AttributeError, ArithmeticError,
            zipfile.BadZipFile, ET.XMLSyntaxError, RuntimeError) as exc:
        sys.exit(f"原表回填失败：{exc}")

