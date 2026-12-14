"""Synthetic RFQ, anonymous engineering volume and local DOCX edit tests."""
from argparse import Namespace
from hashlib import sha256
from io import BytesIO
import json
import subprocess
import sys
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from openpyxl import Workbook, load_workbook

import body_text
import check_package
import delivery_audit
import fill_form


def quote(root):
    template, plan, result = (root / f for f in ("原单.xlsx", "回填.json", "报价单.xlsx"))
    book = Workbook()
    sheet = book.active
    sheet.title = "询价"
    sheet.append(["设备", "台数", "含税单价", "总额"])
    sheet.append(["送料机", 3, "__", "__"])
    sheet["D2"].number_format = "0.00"
    book.save(template)
    cost = root / "核准价.txt"
    cost.write_text("3\n1080.25", encoding="utf-8")
    digest = sha256(template.read_bytes()).hexdigest()
    plan.write_text(json.dumps({"source_sha256": digest, "edits": [
        dict(sheet="询价", cell=cell, expect="__", value=value, basis="本轮核准价")
        for cell, value in (("C2", 1080.25), ("D2", 3240.75))]}), encoding="utf-8")
    run = subprocess.run([sys.executable, "-B", "-X", "utf8", fill_form.__file__,
                          "fill", template, plan, result], capture_output=True, encoding="utf-8")
    assert run.returncode == 0, run.stderr
    assert sha256(template.read_bytes()).hexdigest() == digest
    copy = load_workbook(result)
    assert copy.sheetnames == ["询价"] and copy.active["D2"].number_format == "0.00"
    assert list(copy.active.values) == [tuple(sheet.values)[0], ("送料机", 3, 1080.25, 3240.75)]
    summary = dict(source_id="P", round="一次", currency="CNY", scale=2, rounding="half_up",
                   aggregation="line_then_sum", total="3240.75",
                   lines=[dict(id="L", qty=3, unit_price="1080.25", amount="3240.75",
                               qty_locator="line:1", unit_price_locator="line:2")],
                   references=[dict(output_id="Q", locator="xlsx:询价!D2", value="3240.75", round="一次")])
    data = dict(sources=[dict(id="P", path=cost.name, role="price", round="一次"),
                         dict(id="T", path=template.name, role="template")],
                outputs=[dict(id="Q", path=result.name, role="quote", source_id="T")],
                requirements=[], evidence=[], price_required=True, quote=summary)
    terms = root / "本轮上限.txt"
    terms.write_text("本轮含税总价不得超过下列人民币金额，单位为元。\n3240.75", encoding="utf-8")
    data["sources"].append(dict(id="R", path=terms.name, role="procurement"))
    summary["ceiling"] = dict(source_id="R", locator="line:2", currency="CNY", op="<=", value="3240.75")
    audit = check_package.Audit(data, root.resolve())
    audit.files_check()
    audit.quote_check()
    assert not audit.findings, audit.findings
    summary["total"] = "3240.76"
    audit.quote_check()
    assert any(f["at"] == "quote.total" for f in audit.findings)
    assert any(f["at"] == "quote.ceiling" and "限价条件" in f["message"] for f in audit.findings)
    return "回填 RFQ 原表，识别合计差一分和超限价"


def anonymous(root):
    named, draft, final = (root / f for f in ("商务卷.docx", "施工草稿.docx", "施工方案.docx"))
    firm = "样例施工单位"
    doc = Document()
    doc.core_properties.author = firm
    doc.add_paragraph(firm)
    doc.save(named)
    before = named.read_bytes()
    doc = Document()
    doc.core_properties.author = doc.core_properties.last_modified_by = firm
    doc.add_paragraph("分段组织施工，按图核验各段标高。")
    doc.save(draft)
    doc.sections[0].header.paragraphs[0].text = "施工组织设计"
    p = doc.add_paragraph()
    p.add_run("样例").font.hidden = True
    p.add_run("施工单位").font.hidden = True
    mark = OxmlElement("w:bookmarkStart")
    mark.set(qn("w:id"), "6")
    mark.set(qn("w:name"), firm)
    p._p.append(mark)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "6")
    p._p.append(end)
    link = OxmlElement("w:hyperlink")
    link.set(qn("w:anchor"), firm)
    p._p.append(link)
    with ZipFile(draft) as package:
        doc.add_picture(BytesIO(package.read("docProps/thumbnail.jpeg")))
    dirty = root / "留痕稿.docx"
    doc.save(dirty)
    rules = dict(forbidden_terms=[firm], forbid=["headers", "hidden", "author", "bookmarks", "links"], extensions=[".docx"])
    findings = delivery_audit.Audit(rules).check(dirty)["findings"]
    for term in ("页眉", "隐藏文字", "作者", "书签", "超链接", "图内文字"):
        assert any(term in f["message"] for f in findings), findings
    assert any("段落" in f["at"] and "禁用词" in f["message"] for f in findings)
    delivery_audit.anonymous_copy(draft, final)
    clean = delivery_audit.Audit(dict(rules, filename=final.name)).check(final)
    assert not clean["findings"], clean
    assert Document(draft).core_properties.author == firm
    assert Document(final).paragraphs[0].text == doc.paragraphs[0].text
    assert named.read_bytes() == before and Document(named).paragraphs[0].text == firm
    return "检出隐藏名称、页眉、作者、书签及链接，图片列为待核，保留具名卷"


def latest(root):
    source, plan, output = (root / f for f in ("人工最新版.docx", "续写.json", "局部续写.docx"))
    doc = Document()
    doc.add_heading("验收", level=1)
    body = doc.add_paragraph("验收后提交记录。")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "原有清单"
    doc.add_paragraph("保留其他安排。").runs[0].bold = True
    doc.save(source)
    old = sha256(source.read_bytes()).hexdigest()
    body.text = "双方逐项核对并签收验收记录。"
    body.paragraph_format.line_spacing = 1.5
    body.runs[0].font.size = Pt(12)
    doc.save(source)
    current = sha256(source.read_bytes()).hexdigest()
    extra = "发现差异时，记录差异项并约定复验日期。"
    group = dict(exemplar=2, insert_after=[dict(paragraph=2, expected=body.text, texts=[extra])])
    args = Namespace(command="apply", source=source, plan=plan, output=output)
    plan.write_text(json.dumps(dict(source_sha256=old, groups=[group])), encoding="utf-8")
    try:
        body_text.execute(args)
    except ValueError as exc:
        assert "指纹" in str(exc) and not output.exists()
    else:
        raise AssertionError("旧稿指纹未被拦截")
    plan.write_text(json.dumps(dict(source_sha256=current, groups=[group])), encoding="utf-8")
    assert body_text.execute(args)["inserted"] == 1
    assert sha256(source.read_bytes()).hexdigest() == current
    updated = Document(output)
    paras = updated.paragraphs
    assert len(paras) == 4 and paras[2].text == extra
    assert paras[2].style.paragraph_format.line_spacing == 1.5 and paras[2].style.font.size == Pt(12)
    assert [p._p.xml for p in paras[:2] + paras[3:]] == [p._p.xml for p in Document(source).paragraphs]
    assert updated.tables[0]._tbl.xml == Document(source).tables[0]._tbl.xml
    with ZipFile(source) as old_zip, ZipFile(output) as new_zip:
        for part in set(old_zip.namelist()) - {"word/document.xml", "word/styles.xml"}:
            assert old_zip.read(part) == new_zip.read(part), part
    return "拦截旧稿，按人工版行距和字号续写，原段落与原表未变"
