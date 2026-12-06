"""Index visual objects in the body of a reference DOCX and export reusable raster images."""
import argparse
import hashlib
import json
import posixpath
import re
import tempfile
from pathlib import Path
from urllib.parse import unquote
from zipfile import BadZipFile, ZipFile

from lxml import etree as ET

from read_sources import hash_file


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
V = "{urn:schemas-microsoft-com:vml}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
VISUAL = {W + "drawing", W + "pict", W + "object"}
CAPTION = re.compile(r"^(?:图\s*[0-9０-９一二三四五六七八九十]+|figure\s+\d+)", re.I)
PART = "word/document.xml"


def children(element):
    # AlternateContent is one visible object. Its fallback is not a second appearance.
    if element.tag == MC + "AlternateContent":
        branch = element.find(MC + "Choice")
        if branch is None:
            branch = element.find(MC + "Fallback")
        return [] if branch is None else [branch]
    return [c for c in element if c.tag not in (W + "del", W + "moveFrom")]


def descendants(element):
    """Visible nodes in this paragraph/object, leaving nested paragraphs to their own turn."""
    for child in children(element):
        if child.tag != W + "p":
            yield child
            yield from descendants(child)


def paragraphs(element):
    for child in children(element):
        if child.tag == W + "p":
            yield child
        yield from paragraphs(child)


def visual_objects(element):
    for child in children(element):
        if child.tag in VISUAL:
            yield child
        elif child.tag != W + "p":
            yield from visual_objects(child)


def heading_level(paragraph, styles):
    value = paragraph.find(f"{W}pPr/{W}outlineLvl")
    sid = paragraph.find(f"{W}pPr/{W}pStyle")
    style_id = sid.get(W + "val", "") if sid is not None else ""
    seen = set()
    while value is None and style_id in styles and style_id not in seen:
        seen.add(style_id)
        style = styles[style_id]
        value = style.find(f"{W}pPr/{W}outlineLvl")
        base = style.find(W + "basedOn")
        style_id = base.get(W + "val") if base is not None else None
    if value is not None and value.get(W + "val") in tuple("012345678"):
        return int(value.get(W + "val"))
    return None


def xml(package, part):
    root = ET.fromstring(package.read(part), ET.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError(f"不支持带 DTD 的文档部件：{part}")
    return root


def paragraph_info(body, styles):
    headings = {}
    info = []
    for index, p in enumerate(paragraphs(body), 1):
        nodes = list(descendants(p))
        text = "".join(n.text or "" for n in nodes if n.tag == W + "t").strip()
        level = heading_level(p, styles)
        if level is not None and text:
            headings = {k: v for k, v in headings.items() if k < level}
            headings[level] = text
        style = p.find(f"{W}pPr/{W}pStyle")
        sid = style.get(W + "val", "") if style is not None else ""
        style_name = styles[sid].find(W + "name") if sid in styles else None
        label = style_name.get(W + "val", "") if style_name is not None else ""
        visuals = list(visual_objects(p))
        info.append(dict(index=index, text=text, section=list(headings.values()), visuals=visuals,
                         caption=bool(CAPTION.match(text) or label.lower() in ("caption", "题注")),
                         heading=level is not None))
    return info


def nearby(paras, index, step):
    i = index + step
    while 0 <= i < len(paras):
        p = paras[i]
        if p["section"] != paras[index]["section"] or p["heading"] or p["visuals"]:
            break
        if p["text"]:
            return p
        i += step
    return None


def references(visual):
    nodes = list(descendants(visual))
    warnings = []
    run = next(visual.iterancestors(W + "r"), None)
    if run is not None and any(n.get(W + "val", "1").lower() not in ("0", "false", "off")
                               for tag in ("vanish", "webHidden") for n in run.findall(f"{W}rPr/{W}{tag}")):
        warnings.append("图片所在文字片段已设为隐藏，请检查原页可见内容。")
    if visual.tag in (W + "object", W + "pict"):
        warnings.append("嵌入对象或旧式 VML 的显示可能含预览、裁剪或叠层，请核对原页并导出可见区域。")
    if any(n.get("hidden") in ("true", "1", "on") for n in nodes):
        warnings.append("对象包含隐藏元素，须在原文确认实际可见画面。")
    if any(n.tag == A + "srcRect" and any(v not in ("0", "0%") for v in n.attrib.values()) for n in nodes):
        warnings.append("有裁剪，底图可能含页面上不可见的内容。")
    if any(n.tag == A + "xfrm" and any(n.get(a) not in (None, "0", "false") for a in ("rot", "flipH", "flipV")) for n in nodes):
        warnings.append("有旋转或翻转，请核对可见方向。")
    if any(n.tag in (A + "custGeom", A + "tile") or
           (n.tag == A + "prstGeom" and n.get("prst") != "rect") or
           (n.tag == A + "blip" and any(c.tag != A + "extLst" for c in n)) for n in nodes):
        warnings.append("有蒙版、平铺或图片效果，请按原页显示核对。")
    ids = []
    for n in nodes:
        if n.tag in (A + "blip", V + "imagedata"):
            for key in (R + "embed", R + "id", R + "link"):
                if n.get(key):
                    ids.append((n.get(key), key == R + "link"))
    if len(ids) > 1 or any(n.tag.endswith(("}grpSp", "}wgp", "}wsp")) for n in nodes):
        warnings.append("组合图形或多层对象，单张媒体不能代表整图。")
    layout = "待核"
    if any(n.tag == WP + "anchor" for n in nodes):
        layout = "浮动"
    elif any(n.tag == WP + "inline" for n in nodes):
        layout = "嵌入行内"
    return ids, warnings, layout


def image_bytes(package, rel):
    part = unquote(rel.get("Target", ""))
    part = posixpath.normpath(part.lstrip("/") if part.startswith("/") else posixpath.join("word", part))
    if not rel.get("Type", "").endswith("/image"):
        return None, None, "图像关系或包内媒体缺失。"
    try:
        data = package.read(part)
    except KeyError:
        return None, None, "包内找不到被引用的媒体。"
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return data, ".png", None
    if data.startswith(b"\xff\xd8\xff"):
        return data, ".jpg", None
    return None, None, "此媒体不是可直接插入的 PNG/JPEG；请从原文档导出可见图或重绘。"


def extract(source, folder):
    source_digest = hash_file(source)
    assets = folder / "images"
    assets.mkdir()
    occurrences = []
    with ZipFile(source) as z:
        body = xml(z, PART).find(W + "body")
        if body is None:
            raise ValueError("不能识别此 DOCX 的正文，请用办公软件转换后再试。")
        styles = {s.get(W + "styleId"): s for s in xml(z, "word/styles.xml").findall(W + "style")} if "word/styles.xml" in z.namelist() else {}
        rp = "word/_rels/document.xml.rels"
        rels = {r.get("Id"): r for r in xml(z, rp)} if rp in z.namelist() else {}
        paras = paragraph_info(body, styles)
        for i, p in enumerate(paras):
            for ordinal, obj in enumerate(p["visuals"], 1):
                prev, after = nearby(paras, i, -1), nearby(paras, i, 1)
                caption = next((x["text"] for x in (p, after, prev) if x and x["caption"]), "")
                item = dict(id=f"F{len(occurrences)+1:04d}", section=p["section"],
                            locator=f"{PART} 正文段 {p['index']} / 对象 {ordinal}",
                            paragraph=p["text"][:240], before=prev["text"][:240] if prev else "",
                            after=after["text"][:240] if after else "", caption_candidate=caption)
                ids, warnings, item["layout"] = references(obj)
                item["review"] = warnings
                if not ids:
                    warnings.append("没有可直接提取的位图关系，核对原页中的绘图、图表或嵌入对象。")
                if len(ids) == 1:
                    rid, linked = ids[0]
                    rel = rels.get(rid)
                    if rel is None:
                        warnings.append("未找到媒体引用。")
                    elif linked or rel.get("TargetMode") == "External":
                        warnings.append("外链图片，需用户提供本地原图或可见页面。")
                    elif not warnings:
                        data, ext, problem = image_bytes(z, rel)
                        if problem:
                            warnings.append(problem)
                        else:
                            digest = hashlib.sha256(data).hexdigest()
                            path = assets / (digest + ext)
                            if not path.exists():
                                path.write_bytes(data)
                            item["sha256"] = digest
                            item["image_block"] = {"kind": "image", "path": "images/" + path.name}
                occurrences.append(item)
    if hash_file(source) != source_digest:
        raise ValueError("提图期间来源发生变化，请用保存好的同一版本重新提取。")
    catalog = {"source": source.name, "source_sha256": source_digest, "figures": occurrences}
    (folder / "figures.json").write_text(json.dumps(catalog, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return len(occurrences)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("--out", required=True, type=Path, help="保存内部图材和清册的新目录")
    args = parser.parse_args()
    try:
        if args.source.suffix.lower() != ".docx" or not args.source.is_file():
            raise ValueError("请提供本地 DOCX 参考稿。")
        if args.out.exists():
            raise ValueError("输出目录已存在，请指定新的目录。")
        args.out.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=args.out.parent) as temp:
            stage = Path(temp) / "figures"
            stage.mkdir()
            count = extract(args.source, stage)
            stage.rename(args.out)
        print(f"已登记 {count} 个正文图形对象。清册：{args.out / 'figures.json'}")
    except (OSError, BadZipFile, KeyError, ValueError, ET.XMLSyntaxError) as exc:
        parser.exit(2, str(exc) + "\n")


if __name__ == "__main__":
    main()
