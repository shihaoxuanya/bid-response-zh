"""Inventory local bid sources and extract locatable, unreviewed text. Python 3.10+."""

import argparse
import codecs
import csv
import hashlib
import io
import json
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile


SCHEMA = "bid-response-zh.sources.v1"
PROCUREMENT = {"tender", "template", "amendment", "procurement", "addendum"}
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
IMAGES = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".webp", ".bmp", ".gif", ".heic"}


def current_rule(source):
    return (source.get("role") in PROCUREMENT and source.get("current") is not False
            and not source.get("superseded_by"))


def scope_issue(source, project):
    """Only explicitly restricted sources have to match a particular scope."""
    if source.get("current") is False or source.get("superseded_by") or source.get("role") in {"historical", "reference", "draft"}:
        return "来源已失效或仅供参考，请核对本轮原件"
    quote = project.get("quote")
    for field, label in (("package", "标包"), ("stage", "阶段"), ("round", "轮次")):
        target = project.get(field)
        if field == "round" and not target and isinstance(quote, dict):
            target = quote.get("round")
        if source.get(field) and source[field] != target:
            return f"来源限定的{label}与本轮不符或本轮范围不明"
    return ""


def note(source, locator, reason):
    source["review_items"].append({"locator": locator, "reason": reason})


def block(source, locator, kind, text, **facts):
    source["blocks"].append({"locator": locator, "kind": kind, "text": text, **facts})


def hash_file(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def word_text(node):
    parts = []
    def collect(item):
        if item.tag in (WORD + "del", WORD + "moveFrom", WORD + "txbxContent", WORD + "tbl"):
            return
        if item.tag == WORD + "t":
            parts.append(item.text or "")
        elif item.tag in (WORD + "tab", WORD + "br", WORD + "cr"):
            parts.append("\t" if item.tag == WORD + "tab" else "\n")
        elif item.tag in (WORD + "footnoteReference", WORD + "endnoteReference", WORD + "commentReference"):
            parts.append(f"[{item.tag.split('}')[-1]}:{item.get(WORD + 'id')}]")
        else:
            for child in item:
                collect(child)
    collect(node)
    return "".join(parts)


def word_flow(node):
    # Contents below p/tbl are visited by their own handlers, including nested tables.
    for child in node:
        if child.tag in (WORD + "p", WORD + "tbl"):
            yield child
        elif child.tag not in (WORD + "del", WORD + "moveFrom"):
            yield from word_flow(child)


def read_word_part(source, node, prefix):
    for index, item in enumerate(word_flow(node), 1):
        loc = f"{prefix}/block[{index}]"
        if item.tag == WORD + "p":
            value = word_text(item)
            if value.strip():
                block(source, loc, "paragraph", value)
            if any(item.find(".//" + WORD + tag) is not None for tag in ("drawing", "pict", "object")):
                note(source, loc, "图形、图片或嵌入对象需对照渲染原件。")
            for index_box, box in enumerate(item.iter(WORD + "txbxContent"), 1):
                read_word_part(source, box, f"{loc}/textbox[{index_box}]")
            continue
        for row_no, row in enumerate(item.findall(WORD + "tr"), 1):
            row_loc = f"{loc}/row[{row_no}]"
            cells = []
            before = row.find(f"{WORD}trPr/{WORD}gridBefore")
            col = int(before.get(WORD + "val", "0")) + 1 if before is not None else 1
            for cell in row.findall(WORD + "tc"):
                cell_loc = f"{row_loc}/col[{col}]"
                span = cell.find(f"{WORD}tcPr/{WORD}gridSpan")
                width = int(span.get(WORD + "val", "1")) if span is not None else 1
                merge = cell.find(f"{WORD}tcPr/{WORD}vMerge")
                value = "\n".join(word_text(p) for p in word_flow(cell) if p.tag == WORD + "p")
                cells.append({"locator": cell_loc, "col": col, "column_span": width,
                              "vertical_merge": merge.get(WORD + "val", "continue") if merge is not None else None,
                              "text": value})
                if any(cell.find(".//" + WORD + tag) is not None for tag in ("drawing", "pict", "object")):
                    note(source, cell_loc, "单元格内的图形或对象需阅原表。")
                for n, nested in enumerate((x for x in word_flow(cell) if x.tag == WORD + "tbl"), 1):
                    wrapper = ET.Element("wrapper")
                    wrapper.append(nested)
                    read_word_part(source, wrapper, f"{cell_loc}/nested[{n}]")
                for n, box in enumerate(cell.iter(WORD + "txbxContent"), 1):
                    read_word_part(source, box, f"{cell_loc}/textbox[{n}]")
                col += width
            block(source, row_loc, "table_row", " | ".join(c["text"] for c in cells), cells=cells)


def read_docx(path, source):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        doc = ET.fromstring(z.read("word/document.xml"))
        body = doc.find(WORD + "body")
        if body is None:
            raise ValueError("未识别 Word 正文 XML 命名空间")
        read_word_part(source, body, "word/document.xml")
        parts = sorted(x for x in names if re.fullmatch(r"word/(?:header\d+|footer\d+|footnotes|endnotes|comments)\.xml", x))
        for part in parts:
            root = ET.fromstring(z.read(part))
            if part.endswith(("footnotes.xml", "endnotes.xml", "comments.xml")):
                for entry in root:
                    if entry.get(WORD + "type") in {"separator", "continuationSeparator"}:
                        continue
                    read_word_part(source, entry, f"{part}/id[{entry.get(WORD + 'id')}]")
            else:
                read_word_part(source, root, part)
        if any(doc.find(".//" + WORD + tag) is not None for tag in ("ins", "del", "moveTo", "moveFrom")):
            note(source, "word/document.xml", "检测到修订。以可见新增正文为抽取视图，核对原文件约定的生效版本。")
        attachments = [n for n in names if n.startswith(("word/embeddings/", "word/media/"))]
        if attachments:
            note(source, "word/media | embeddings", f"包内含 {len(attachments)} 个媒体或嵌入项，需核对图中文字、附件内容和显示位置。")
        if doc.find(".//" + WORD + "altChunk") is not None:
            note(source, "word/document.xml", "含外部格式嵌入内容 altChunk，打开原文确认。")
    source["locator_basis"] = "OOXML 部件/顺序块/网格行列，Word 页码须渲染后确定。"


def rich_text(item):
    return "".join(t.text or "" for t in item.iter(SHEET + "t"))


def read_xlsx(path, source):
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        book = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = book.find(SHEET + "sheets")
        if sheets is None:
            raise ValueError("未识别 Excel 工作表命名空间")
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target", "") for r in rels if r.get("TargetMode") != "External"}
        strings = []
        if "xl/sharedStrings.xml" in names:
            strings = [rich_text(item) for item in ET.fromstring(z.read("xl/sharedStrings.xml"))]
        source["worksheets"] = []
        for sheet in sheets:
            title = sheet.get("name")
            target = targets.get(sheet.get(REL + "id"), "")
            path_in_zip = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            source["worksheets"].append({"name": title, "state": sheet.get("state", "visible"), "part": path_in_zip})
            if "worksheets/" not in path_in_zip or path_in_zip not in names:
                note(source, title, "图表工作表、外部工作表或未识别的工作表类型，需打开原簿。")
                continue
            root = ET.fromstring(z.read(path_in_zip))
            for row in root.iter(SHEET + "row"):
                row_loc = f"{title}!row[{row.get('r')}]"
                cells = []
                for c in row.findall(SHEET + "c"):
                    coord = c.get("r", "?")
                    loc = f"{title}!{coord}"
                    kind = c.get("t", "n")
                    raw = c.findtext(SHEET + "v")
                    formula = c.find(SHEET + "f")
                    val = raw or ""
                    if kind == "s" and raw is not None:
                        val = strings[int(raw)]
                    elif kind == "inlineStr":
                        val = rich_text(c)
                    facts = {"locator": loc, "address": coord, "text": val, "type": kind}
                    if c.get("s"):
                        facts["style_id"] = c.get("s")
                    if formula is not None:
                        facts.update(formula=formula.text or "", formula_attributes=dict(formula.attrib), cached_value=raw)
                        if not raw:
                            note(source, loc, "公式缓存缺失，需在原簿确认计算结果。")
                    cells.append(facts)
                if cells:
                    text = " | ".join(c["address"] + "=" + (c["text"] or c.get("formula", "")) for c in cells)
                    block(source, row_loc, "sheet_row", text, cells=cells, hidden=row.get("hidden") in ("1", "true"))
            for item in root.iter(SHEET + "mergeCell"):
                block(source, f"{title}!{item.get('ref')}", "merged_range", item.get("ref", ""))
            if any(root.find(".//" + SHEET + name) is not None for name in ("drawing", "legacyDrawing", "oleObjects", "headerFooter")):
                note(source, title, "含图形、批注、页眉页脚或嵌入对象，需查原表图文和显示格式。")
        if any(n.startswith(("xl/comments", "xl/threadedComments/", "xl/externalLinks/")) for n in names):
            note(source, "workbook", "含批注或外部链接，需在原簿查看附加说明、公式来源。")
    source["locator_basis"] = "工作表名和实际单元格坐标；数值为存储值，日期/百分比/计量口径结合原表显示；公式不会重算。"


def pdf_page(source, n, value, images=None):
    loc = f"PDF:p{n}"
    block(source, loc, "pdf_page", value)
    if len(re.sub(r"\s+", "", value)) < 40 or "\ufffd" in value or "(cid:" in value:
        note(source, loc, "文本稀少或含异常字符。对照原页图像检查扫描件、封面、符号、印章及空白页。")
    elif images:
        note(source, loc, "含图片。核对图内的条款、证据或说明。")


def read_pdf(path, source):
    try:
        import pdfplumber
    except ImportError:
        pdfplumber = None
    if pdfplumber is None:
        binary = shutil.which("pdftotext")
        if not binary:
            raise RuntimeError("本机无 pdfplumber 或 pdftotext，请用带依赖的 Python 或打开原件抽取。")
        data = subprocess.run([binary, "-layout", "-enc", "UTF-8", str(path), "-"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True)
        pages = data.stdout.decode("utf-8").split("\f")
        if pages and not pages[-1].strip():
            pages.pop()
        for n, value in enumerate(pages, 1):
            pdf_page(source, n, value)
        source["page_count"] = len(pages)
        note(source, "PDF", "使用 pdftotext 逐页文本回退；未提取表格网格与图片区域，需逐页核原件。")
    else:
        with pdfplumber.open(path) as pdf:
            source["page_count"] = len(pdf.pages)
            for n, page in enumerate(pdf.pages, 1):
                loc = f"PDF:p{n}"
                try:
                    pdf_page(source, n, page.extract_text() or "", page.images)
                except Exception as exc:
                    note(source, loc, f"本页文字提取失败，核原页：{exc}")
                try:
                    for table_no, table in enumerate(page.find_tables(), 1):
                        for row_no, row in enumerate(table.extract(), 1):
                            row_loc = f"{loc}/table[{table_no}]/row[{row_no}]"
                            cells = [{"locator": f"{row_loc}/col[{col}]", "col": col, "text": val or ""} for col, val in enumerate(row, 1)]
                            block(source, row_loc, "pdf_table_row", " | ".join(c["text"] for c in cells), cells=cells, table_bbox=list(table.bbox))
                except Exception as exc:
                    note(source, loc, f"本页表格抽取失败，核对分栏、表头与跨页：{exc}")
                finally:
                    if hasattr(page, "close"):
                        page.close()
    source["locator_basis"] = "PDF 物理页从 1 计，版面印刷页码另记；表格为位置候选，可与整页文字重叠，不推断跨页。"


def decode_text(path):
    data = path.read_bytes()
    if data.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        return data.decode("utf-32"), "utf-32"
    if data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return data.decode("utf-16"), "utf-16"
    if b"\0" in data:
        raise ValueError("文本含 NUL 字节；编码或格式待核。")
    try:
        return data.decode("utf-8-sig"), "utf-8"
    except UnicodeDecodeError:
        return data.decode("gb18030"), "gb18030"


def read_text(path, source):
    value, encoding = decode_text(path)
    source["encoding"] = encoding
    if path.suffix.lower() in {".csv", ".tsv"}:
        reader = csv.reader(io.StringIO(value, newline=""), delimiter="," if path.suffix.lower() == ".csv" else "\t")
        for n, row in enumerate(reader, 1):
            loc = f"record[{n}]"
            cells = [{"locator": f"{loc}/col[{i}]", "col": i, "text": v} for i, v in enumerate(row, 1)]
            block(source, loc, "delimited_row", " | ".join(row), end_line=reader.line_num, cells=cells)
    else:
        for n, line in enumerate(value.splitlines(), 1):
            if line.strip():
                block(source, f"line[{n}]", "line", line)


def inspect(path):
    path_key = os.path.normcase(str(path)).encode("utf-8", "surrogatepass")
    item = {"source_id": "S-" + hashlib.sha256(path_key).hexdigest()[:16], "path": str(path), "sha256": None,
            "status": "pending", "review_state": "unreviewed", "blocks": [], "review_items": []}
    try:
        item["sha256"] = hash_file(path)
        ext = path.suffix.lower()
        if ext in (".docx", ".docm"):
            read_docx(path, item)
        elif ext in (".xlsx", ".xlsm"):
            read_xlsx(path, item)
        elif ext == ".pdf":
            read_pdf(path, item)
        elif ext in (".txt", ".md", ".csv", ".tsv"):
            read_text(path, item)
        else:
            item["status"] = "visual_review" if ext in IMAGES else "unsupported"
            note(item, "原件", "图片需查看原图或 OCR 后逐页核对。" if ext in IMAGES else "未解析的文件类型。打开原件，必要时保留原件并另存可读副本。")
            return item
        if hash_file(path) != item["sha256"]:
            item["status"] = "changed_during_read"
            note(item, "原件", "读取期间原件内容变更，请重新提取此来源。")
        else:
            if not item["blocks"]:
                note(item, "原件", "未提取可定位文字或表格。请核对原件、读取权限与格式。")
            item["status"] = "extracted_with_flags" if item["review_items"] else "extracted"
    except Exception as exc:
        item["status"] = "partial_error" if item["blocks"] else "read_error"
        note(item, "原件", f"{type(exc).__name__}: {exc}")
    return item


def collect_inputs(inputs, out):
    found, notices = set(), []
    for supplied in inputs:
        path = supplied.resolve()
        if path == out:
            raise ValueError("输出文件不能是显式指定的来源。")
        if not path.is_dir():
            found.add(path)
            continue
        def walk_error(exc):
            notices.append({"path": str(exc.filename), "reason": str(exc)})
        for current, dirs, files in os.walk(path, onerror=walk_error, followlinks=False):
            base = Path(current)
            for name in list(dirs):
                sub = base / name
                if sub.is_symlink() or (hasattr(sub, "is_junction") and sub.is_junction()):
                    dirs.remove(name)
                    notices.append({"path": str(sub), "reason": "未递归目录链接，可显式提供其目标。"})
            for name in files:
                entry = base / name
                if entry.is_symlink():
                    notices.append({"path": str(entry), "reason": "目录包含文件链接，需显式提供目标以读取。"})
                    continue
                child = entry.resolve()
                if child != out:
                    found.add(child)
    return sorted(found, key=lambda p: (str(p).casefold(), str(p))), notices


def write_result(out, payload):
    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=out.parent, suffix=".tmp", delete=False) as handle:
        tmp = Path(handle.name)
        try:
            json.dump(payload, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
        except BaseException:
            handle.close()
            tmp.unlink(missing_ok=True)
            raise
    try:
        os.replace(tmp, out)
    finally:
        tmp.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inputs", nargs="+", type=Path, help="Local source files or directories (recursively scanned)")
    parser.add_argument("--out", required=True, type=Path, help="Inventory .json path, preferably outside all input directories")
    args = parser.parse_args()
    out = args.out.resolve()
    if out.suffix.casefold() != ".json" or args.out.is_symlink():
        parser.error("输出须为普通 .json 路径。")
    if out.exists():
        try:
            existing = json.loads(out.read_text(encoding="utf-8"))
            if not isinstance(existing, dict) or existing.get("schema_version") != SCHEMA:
                raise ValueError
        except (ValueError, OSError):
            parser.error("输出位置已有其他文件，请换一个路径。")
    try:
        paths, notices = collect_inputs(args.inputs, out)
    except ValueError as exc:
        parser.error(str(exc))
    sources = [inspect(path) for path in paths]
    counts = {}
    for source in sources:
        key = source["status"]
        counts[key] = counts.get(key, 0) + 1
    payload = {"schema_version": SCHEMA, "inputs": [str(p.resolve()) for p in args.inputs],
               "sources": sources, "notices": notices,
               "summary": {"source_count": len(sources), "status_counts": counts,
                           "reviewed_count": 0, "review_item_count": sum(len(s["review_items"]) for s in sources)}}
    write_result(out, payload)
    print(json.dumps(payload["summary"], ensure_ascii=True))
    if not sources:
        print("No input files found; verify the source folder.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
