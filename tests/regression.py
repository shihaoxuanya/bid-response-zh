"""Run synthetic cross-industry checks on real local files. No network or project data."""
import argparse
from copy import deepcopy
from decimal import Decimal
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml.ns import qn
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from check_package import Audit, read_position
from check_letter import compare, filled_text
from compose_response import compose
from coverage import audit as coverage
from evaluate import evaluate
from project_profile import profile
from read_sources import inspect, SCHEMA
from workpapers import workbook
import volumes


def save(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def record(path, role):
    raw = inspect(path)
    assert raw["status"] == "extracted", raw.get("review_items")
    return raw, dict(id=raw["source_id"], sha256=raw["sha256"], path=path.name, role=role)


def source(root, text, name="邀请.txt", role="procurement"):
    path = root / name
    if path.suffix == ".docx":
        doc = Document()
        for line in text.splitlines():
            if line.startswith("行业："):
                cells = doc.add_table(rows=1, cols=2).rows[0].cells
                cells[0].text, cells[1].text = line.split("：", 1)
            else:
                doc.add_paragraph(line)
        doc.save(path)
    else:
        path.write_text(text, encoding="utf-8")
    return record(path, role)


def scan(root, text, industry, method, streams, sections, file="邀请.docx", task="编制本轮文件"):
    raw, entry = source(root, text, file)
    for block in raw["blocks"]:
        assert read_position(root / file, block["locator"]) == block["text"]
    inventory = dict(schema_version=SCHEMA, sources=[raw])
    data = dict(sources=[entry], requirements=[], evidence=[], outputs=[])
    result = profile(inventory, data, task)
    save(root / "候选画像.json", result)
    assert not result["conflicts"], result["conflicts"]
    for key, value in (("行业", industry), ("采购方式", method), ("任务阶段", task)):
        assert value in [r["value"] for r in result["fields"][key]], (key, result["fields"][key])
    assert set(result["suggested_streams"]) == set(streams), result["suggested_streams"]
    assert result["section_candidates"] == sections, result["section_candidates"]
    return result, data, inventory


def make_doc(root, result, data, texts, table=None):
    sections = result["section_candidates"]
    assert len(texts) == len(sections)
    title = result["fields"]["文件名称"][0]["value"]
    blocks = []
    for heading, text in zip(sections, texts):
        blocks.extend([dict(kind="heading", text=heading), dict(kind="paragraph", text=text)])
    if table:
        blocks.append(table)
    spec = save(root / "编制片段.json", dict(title=title, blocks=blocks))
    out = root / (title + ".docx")
    compose(spec).save(out)
    doc = Document(out)
    assert [p.text for p in doc.paragraphs] == [title] + [s for pair in zip(sections, texts) for s in pair]
    assert doc.styles["Heading 1"].element.xpath("./w:pPr/w:numPr/w:numId")
    data["outputs"] = [dict(id="O", role="response", path=out.name)]
    return doc


def require(data, block, key, response="已列明办理方法", **extra):
    req = dict(id=key, source_id=data["sources"][0]["id"], locator=block["locator"],
               source_text=block["text"], scope="applicable", status="met",
               basis="response", response=response, destination="O")
    req.update(extra)
    data["requirements"].append(req)
    return req


def audit(data, root):
    check = Audit(data, root, read_evidence=True)
    check.files_check()
    check.requirements_check()
    check.quote_check()
    return [f["message"] for f in check.findings]


def basis(data, method, line, excerpt, **params):
    data["evaluation"] = dict(method=method, source_id=data["sources"][0]["id"],
                              locator=f"line:{line}", excerpt=excerpt, **params)


def integration(root):
    text = """项目名称：档案查阅系统异地恢复
行业：信息化
主体性质：政府机关
采购方式：公开招标
采购标的：系统集成与联调
履约地点：示例地区
适用规则：本次政府采购专用须知
评审办法：演练和核验各十分，按原始分比例分别占35%和65%，演练至少六分。
预算：80万元
最高限价：72万元
标包划分：不分包
参与角色：投标人
联合体要求：不接受联合体
指定格式：按规定目录编制
电子平台：指定平台
匿名要求：明标
现场安排：现场演示
阶段安排：先技术评审，本轮不报价
文件名称：技术投标文件
文件组成：演练安排、核验记录
标识说明：★仅用于评分；#表示实质性要求
#必须给出核验方法，否则响应无效。
★说明异常中止后的恢复步骤。"""
    p, data, inv = scan(root, text, "信息化", "公开招标", ["integration"], ["演练安排", "核验记录"], "采购.txt")
    assert set(p["unlocated"]) == {"采购方"}, p["unlocated"]
    assert p["symbol_candidates"]["★"][0]["value"] == "评分"
    assert p["symbol_candidates"]["#"][0]["value"] == "实质性要求"
    assert "响应无效" in p["fields"]["否决条件"][-1]["value"]
    blocks = inv["sources"][0]["blocks"]
    first = "技术响应：演练中止时，停止写入，核对原端记录后再切回，登记中止原因。"
    second = "技术响应：恢复后按档号抽查记录与附件的对应关系，留存两端核对表。"
    doc = make_doc(root, p, data, [first, second], dict(kind="table", role="response_deviation",
                   headers=["技术要求", "响应／偏离情况"], rows=[[blocks[-2]["text"], second]]))
    table = doc.tables[0]
    assert table.cell(1, 0).text == blocks[-2]["text"] and table.autofit
    assert table._tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")) == "5000"
    assert len(table._tbl.tblPr.find(qn("w:tblBorders"))) == 6
    assert table.cell(0, 0)._tc.xpath("./w:tcPr/w:shd")
    assert not doc.paragraphs[2]._p.xpath("./w:pPr/w:numPr")
    data.update(price_required=False, subject_label="投标人", source_reviews=[], profile=[])
    for field, rows in p["fields"].items():
        for row in rows:
            if row["kind"] == "label":
                data["profile"].append(dict(field=field, value=row["value"], basis=row["locator"], scope="本轮"))
    for i, block in enumerate(blocks, 1):
        review = dict(source_id=data["sources"][0]["id"], locator=block["locator"])
        if i in (22, 23):
            require(data, block, str(i), second if i == 22 else first)
            review.update(state="mapped", requirement_ids=[str(i)])
        else:
            review.update(state="background", reason="只核对演练与核验两项的示例片段，其他条款另核")
        data["source_reviews"].append(review)
    assert not coverage(inv, data, root)["findings"]
    assert coverage(inv, dict(data, source_reviews=data["source_reviews"][:-1]), root)["findings"]
    assert not audit(data, root)
    basis(data, "weighted", 8, blocks[7]["text"], gates=["22"], items=[
        dict(requirement_id="23", score=8, max=10, weight=35, min=6),
        dict(requirement_id="22", score=9, max=10, weight=65)])
    assert Decimal(evaluate(data, root)["simulation"]["score"]) == Decimal("86.5")
    workbook(data).save(root / "内部核查.xlsx")
    book = load_workbook(root / "内部核查.xlsx")
    assert book["项目画像"]["B2"].value == "档案查阅系统异地恢复"
    assert book["逐条响应"]["C2"].value == blocks[-2]["text"]
    data["evaluation"]["items"][0]["score"] = 5
    result = evaluate(data, root)
    assert "score" not in result["simulation"] and "低于" in result["findings"][0]["message"]
    return "识别17项画像，保留原文和表格样式，核对来源遗漏、加权与最低分"


def equipment(root, hospital=False):
    if hospital:
        p, data, inv = scan(root, """行业：医疗设备
采购主体性质：医院
采购方式：询价采购
采购标的：医疗设备供货
文件名称：应答文件
文件组成：配置明细、实测凭据
★表示必须附对应型号记录，缺失即无效响应。
★原厂实测记录须与拟供型号一致。""", "医疗设备", "询价采购", ["goods"], ["配置明细", "实测凭据"])
        assert "必须附" in p["symbol_candidates"]["★"][0]["value"]
        assert not p["fields"]["规则和标准"]
    else:
        p, data, inv = scan(root, """行业：计算设备
单位性质：中央企业
采购方式：邀请招标
采购标的：服务器及存储设备采购
适用制度：集团本轮采购细则
文件名称：应答书
文件组成：供货范围、原厂记录
核对设备型号和版本。""", "计算设备", "邀请招标", ["goods"], ["供货范围", "原厂记录"])
        assert p["fields"]["规则和标准"][0]["value"] == "集团本轮采购细则"
    make_doc(root, p, data, ["拟供型号 K2，版本 V3。", "查验制造方记录所列版本和型号。"])
    data.update(price_required=False, subject="经销方")
    proof, entry = source(root, "制造方 K2 V3\n制造方 K20 V2", "实测.txt", "proof")
    data["sources"].append(entry)
    ev = dict(id="E", source_id=entry["id"], subject="制造方", model="K2", version="V3",
              locator="line:1", excerpt=proof["blocks"][0]["text"])
    data["evidence"] = [ev]
    require(data, inv["sources"][0]["blocks"][-1], "R", basis="evidence", evidence_ids=["E"],
            criterion=dict(subject="制造方", model="K2", version="V3"))
    assert not audit(data, root)
    ev.update(locator="line:2", excerpt=proof["blocks"][1]["text"])
    assert any("完整所投型号" in s for s in audit(data, root))
    ev.update(version="V2")
    assert any("版本" in s for s in audit(data, root))
    ev.update(subject="经销方")
    assert any("主体" in s for s in audit(data, root))
    return "核对本项目星号及原厂证明，识别主体错配" if hospital else "区分服务器与服务，识别同前缀型号和版本错配"


def bank(root):
    p, data, _ = scan(root, """行业：金融
单位性质：银行
采购方式：框架协议采购
采购标的：信息系统运维
文件名称：服务应答书
文件组成：人员安排、驻场承诺
适用规则：本行外包管理约定
服务地点：甲区""", "金融", "框架协议采购", ["services"], ["人员安排", "驻场承诺"])
    make_doc(root, p, data, ["每班安排2人到岗。", "每班安排3人到岗。"])
    data["consistency"] = [dict(name="驻场人数", numeric=True, refs=[
        dict(output_id="O", locator=f"docx:p:{i}", prefix="每班安排", suffix="人到岗。") for i in (3, 5)])]
    failure = evaluate(data, root)["findings"][0]
    assert failure["level"] == "blocker" and "不一致" in failure["message"]
    repaired = Document(root / data["outputs"][0]["path"])
    repaired.paragraphs[4].text = "每班安排2人到岗。"
    repaired.save(root / "复核稿.docx")
    data["outputs"][0]["path"] = "复核稿.docx"
    assert not evaluate(data, root)["findings"]
    return "回读两个章节，发现人数冲突，修改后复核一致"


def software(root):
    p, data, _ = scan(root, """行业：互联网
企业性质：民营企业
采购方式：RFP
采购范围：定制开发
文件名称：方案建议书
文件组成：功能验证、代码移交""", "互联网", "RFP", ["software"], ["功能验证", "代码移交"])
    make_doc(root, p, data, ["按旧版桃园项目验收。", "交接时核对代码清单和版本记录。"])
    data["legacy_terms"] = ["旧版桃园项目"]
    findings = evaluate(data, root)["findings"]
    assert len(findings) == 1 and "旧版桃园项目" in findings[0]["message"]
    assert "block[3]" in findings[0]["at"]
    assert not p["fields"]["规则和标准"]
    return "自定建议书目录，定位旧项目名称到段落"


def works(root):
    p, data, _ = scan(root, """行业：建筑
采购方式：公开招标
承包范围：屋面施工
评标办法：经评审的最低投标价法，先查资格。
文件名称：投标文件
文件组成：施工顺序、竣工移交""", "建筑", "公开招标", ["works"], ["施工顺序", "竣工移交"], "须知.txt")
    make_doc(root, p, data, ["先核对屋面分区和图纸版次。", "逐区核对完工记录并办理移交。"])
    raw, entry = source(root, "甲 不合格 18\n乙 合格 27\n丙 合格 26", "本轮记录.txt", "evaluation_record")
    data.update(stage="末轮")
    data["sources"].append(entry)
    basis(data, "lowest", 4, "经评审的最低投标价法", complete=True,
          candidates=[dict(id=s[0], eligible="不合格" not in s, value=int(s.split()[-1]),
                           source_id=entry["id"], excerpt=s, locator=f"line:{n}")
                      for n, s in enumerate([b["text"] for b in raw["blocks"]], 1)])
    assert evaluate(data, root)["simulation"]["shortlist"] == ["丙"]
    entry.update(stage="首轮")
    assert "shortlist" not in evaluate(data, root)["simulation"]
    entry.update(stage="末轮", role="historical")
    assert "shortlist" not in evaluate(data, root)["simulation"]
    return "排除资格未通过的低价，拦截异轮和历史候选记录"


def property_service(root):
    p, data, inv = scan(root, """行业：后勤
单位性质：高校
采购方式：比选采购
标的类型：物业保洁服务
文件名称：比选应答书
文件组成：一、交接班；二、抽查安排
评审办法：合格制，须提交交接班安排。
★园区日常保洁""", "后勤", "比选采购", ["services"], ["一、交接班", "二、抽查安排"], "比选.txt")
    assert not p["symbol_candidates"] and not p["fields"]["规则和标准"]
    assert p["unresolved_symbols"]["★"][0]["locator"] == "line[8]"
    # Fixed labels should round-trip without acquiring an extra automatic number.
    spec = save(root / "原目录.json", dict(blocks=[
        dict(kind="heading", text=heading, preserve_heading=True) for heading in p["section_candidates"]]))
    out = root / "比选应答书.docx"
    doc = compose(spec)
    doc.paragraphs[1].insert_paragraph_before("交班人员逐区登记未完成事项，接班人员核对后签收。")
    doc.add_paragraph("依抽查单逐区复验。")
    doc.save(out)
    assert Document(out).paragraphs[2].text == "二、抽查安排"
    data["outputs"].append(dict(id="O", role="response", path=out.name))
    require(data, inv["sources"][0]["blocks"][6], "G")
    basis(data, "qualified", 7, "合格制，须提交交接班安排。", gates=["G"])
    assert evaluate(data, root)["simulation"]["checked_gates"] == ["G"]
    return "保留原目录，核对合格条件，未给无定义星号赋义"


def consultation(root):
    p, data, inv = scan(root, """行业：管理咨询
采购方式：竞争性磋商
采购内容：咨询服务
文件名称：磋商响应文件
文件组成：访谈、成果复核
阶段安排：首次仅交方案，禁止报价。
评审办法：按阶段核查。""", "管理咨询", "竞争性磋商", ["services"], ["访谈", "成果复核"], "通知.txt")
    make_doc(root, p, data, ["分岗访谈并请受访方确认记录。", "登记异议及处理结论。"])
    data.update(price_required=False, price_forbidden=True, stage="首次")
    require(data, inv["sources"][0]["blocks"][5], "A")
    assert not audit(data, root)
    bad = deepcopy(data)
    bad["outputs"][0]["role"] = "quote"
    assert any("禁止报价" in msg for msg in audit(bad, root))
    new, update = source(root, "采购方式：竞争性磋商\n文件名称：最后报价表\n阶段安排：二次报价，仅收最终表格，本通知全文替代首次通知。",
                         "二次通知.txt", "amendment")
    inv["sources"].append(new)
    data["sources"].append(update)
    data["sources"][0].update(superseded_by=update["id"])
    data.update(stage="末次", price_required=True, price_forbidden=False)
    current = profile(inv, data, "二次报价")
    assert [r["value"] for r in current["fields"]["文件名称"]] == ["最后报价表"]
    assert not current["section_candidates"]
    messages = audit(data, root)
    assert any("报价依据" in msg for msg in messages) and any("有效采购依据" in msg for msg in messages)
    return "首轮禁价，二次通知替换原要求，识别沿用旧条款和缺报价"


def lots(root):
    raw, entry = source(root, """行业：展陈
采购方式：入围采购
标包划分：甲包和乙包
标包：甲包
采购范围：展柜供货、展厅施工、软件开发、系统集成和运维
文件组成：到货、施工、开发、联调、运维
文件名称：入围申请书
标包：乙包
采购范围：讲解服务
文件组成：讲解计划
文件名称：服务说明""")
    old, ref = source(root, "文件名称：投标文件\n采购范围：云平台\n适用规则：政府采购\n★表示否决", "参考.txt", "reference")
    inv = dict(schema_version=SCHEMA, sources=[raw, old])
    data = dict(sources=[entry, ref], package="甲包", stage="入围", evidence=[], requirements=[], outputs=[],
                price_required=False)
    def select(numbers):
        entry["profile_locs"] = [raw["blocks"][i - 1]["locator"] for i in numbers]
        result = profile(inv, data, "入围")
        assert not result["conflicts"] and not result["symbol_candidates"] and not result["fields"]["规则和标准"]
        assert result["fields"]["行业"][0]["value"] == "展陈" and result["fields"]["采购方式"][0]["value"] == "入围采购"
        return result
    a = select(range(1, 8))
    assert set(a["suggested_streams"]) == {"goods", "works", "software", "integration", "services"}
    assert a["section_candidates"] == ["到货", "施工", "开发", "联调", "运维"]
    make_doc(root, a, data, ["清点展柜。", "复核点位。", "核对控制逻辑。", "逐柜联调。", "移交值守记录。"])
    _, proof = source(root, "甲厂展柜供货\n乙方讲解服务", "分工.txt", "evidence")
    data["sources"].append(proof)
    data["evidence"] = [dict(id="E1", subject="甲厂", package="甲包", source_id=proof["id"], locator="line:1", excerpt="甲厂展柜供货"),
                        dict(id="E2", subject="乙方", package="乙包", source_id=proof["id"], locator="line:2", excerpt="乙方讲解服务")]
    req = require(data, raw["blocks"][4], "R", basis="evidence", criterion=dict(subject="甲厂"), evidence_ids=["E1"])
    assert not audit(data, root)
    assert "标包" in [c.value for c in workbook(data)["资料索引"][1]]
    req["evidence_ids"] = ["E2"]
    assert any("标包" in msg for msg in audit(data, root))
    data["package"] = "乙包"
    b = select([1, 2, 3, 8, 9, 10, 11])
    assert b["section_candidates"] == ["讲解计划"] and b["suggested_streams"] == ["services"]
    make_doc(root, b, data, ["依参观路线试讲，登记需校订的展品说明。"])
    return "甲包组合五类工作，乙包仅讲解，发现串包证明并排除历史样稿"


def nonstandard(root):
    raw, entry = source(root, "本次采用两阶段样件遴选。第一阶段只收《试制计划》，称参与者为候选商，禁止附价。"
                              "按“造型还原、运输核验”顺序写两节。★只用于观感加分。△表示不响应即不进入下轮。")
    inv = dict(schema_version=SCHEMA, sources=[raw])
    data = dict(sources=[entry])
    result = profile(inv, data, "试制")
    assert result["fields"]["采购方式"][0]["value"] == "两阶段样件遴选"
    assert result["fields"]["参与角色"][0]["value"] == "候选商"
    assert result["fields"]["否决条件"] and result["fields"]["阶段和报价"]
    assert result["symbol_candidates"]["★"][0]["value"] == "观感加分"
    assert result["symbol_candidates"]["△"][0]["value"] == "不响应即不进入下轮"
    assert result["section_candidates"] == ["造型还原", "运输核验"] and not result["suggested_streams"]
    make_doc(root, result, data, ["按样稿核对轮廓和配色。", "试装后核对箱内净宽并记下差值。"])
    assert data["outputs"][0]["path"] == "试制计划.docx"
    return "自定义称谓、阶段和淘汰条件，按指定两节出稿"


def specific(root, check, text, industry, method, streams, sections, task):
    scan(root, text, industry, method, streams, sections, task=task)
    folder = root / "工作区"
    folder.mkdir()
    return check(folder)


def fixed_letter(root):
    original = "附件 3：投标函\n项目：____，编号：____。\n报价______（用文字和数字表示）\n代表：____（签字）"
    edits = [dict(line=2, column=4, expect="____", value="保洁", basis="项目名称栏"),
             dict(line=2, column=12, expect="____", value="A12345", basis="项目编号栏")]
    save(root / "填报.json", edits)
    (root / "原函.txt").write_text(original, encoding="utf-8")
    filled = filled_text(original, edits)
    assert filled == original.replace("项目：____，编号：____。", "项目：保洁，编号：A12345。")
    doc = Document()
    for line in filled.split("\n"):
        p = doc.add_paragraph()
        p.add_run(line[:3])
        p.add_run(line[3:])
    path = root / "投标函.docx"
    doc.save(path)
    actual = "\n".join(p.text for p in Document(path).paragraphs)
    (root / "成稿回读.txt").write_text(actual, encoding="utf-8")
    assert compare(original, actual, edits)["matched"]
    for before, after in [("附件 3：", "3. "), ("，", ","), ("编号", "项目编号"),
                          ("A12345", "A12346"), ("用文字和数字表示", "大写"),
                          ("（签字）", ""), ("保洁", "保洁，免费延保一年")]:
        assert not compare(original, actual.replace(before, after), edits)["matched"]
    assert not compare(original, actual + "。", edits)["matched"]
    for bad in [edits * 2, [dict(edits[0], expect="__X_")], [dict(edits[0], basis="")]]:
        try:
            compare(original, actual, bad)
        except ValueError:
            continue
        raise AssertionError("错误或重复的填报位置未被拦截")
    return "回读 Word 函件，保留原题、括注和签字栏，检出同句增改、错填、删除和标点差异"


CASES = [
    ("政府信息化集成", integration),
    ("央企服务器与存储", equipment),
    ("银行运维", bank),
    ("民企软件开发", software),
    ("医院医疗设备", lambda r: equipment(r, True)),
    ("建筑施工", works),
    ("物业与后勤", property_service),
    ("工业机械设备", lambda r: specific(r, volumes.quote,
        "行业：机械制造\n采购方式：RFQ\n采购范围：送料机设备采购\n文件名称：报价单\n指定模板：原单.xlsx",
        "机械制造", "RFQ", ["goods"], [], "仅填写报价单")),
    ("竞争性磋商服务", consultation),
    ("工程技术暗标", lambda r: specific(r, volumes.anonymous,
        "行业：工程\n采购方式：邀请招标\n采购内容：施工\n匿名要求：施工方案禁止单位名、页眉、隐藏文字、作者、书签、超链接，商务卷具名",
        "工程", "邀请招标", ["works"], [], "仅审核技术暗标")),
    ("多包多供应商", lots),
    ("人工最新版局改", lambda r: specific(r, volumes.latest,
        "行业：科研\n采购方式：单一来源采购\n标的类型：仪器供货", "科研", "单一来源采购", ["goods"], [], "仅补验收段落")),
    ("无行业模板的样件遴选", nonstandard),
    ("指定投标函逐字核对", fixed_letter),
]


def run(root):
    lines = ["# 跨行业回归验证", "", "使用合成输入和真实文件读写。仅覆盖列出的场景。", "",
             "| 场景 | 检查结果 |", "| --- | --- |"]
    for n, (name, test) in enumerate(CASES, 1):
        folder = root / f"{n:02d} {name}"
        folder.mkdir()
        result = test(folder)
        print(f"PASS {n:02d} {name}  {result}", flush=True)
        lines.append(f"| {n}. {name} | 通过。{result} |")
    (root / "验证结果.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--keep", type=Path, help="新建目录保留合成样件和结果")
    args = parser.parse_args()
    if not __debug__:
        parser.error("请关闭 Python 优化模式以启用断言")
    if args.keep:
        args.keep.mkdir(parents=True)
        run(args.keep.resolve())
    else:
        with TemporaryDirectory() as tmp:
            run(Path(tmp).resolve())
