"""Find project-specific facts and routing clues in a read_sources inventory."""
import argparse
import json
from pathlib import Path
import re

from new_output import publish
from read_sources import SCHEMA, current_rule, scope_issue


# Labels are ways to find evidence, never a list of mandatory requirements.
LABELS = {
    "项目": "项目名称|采购项目|标的名称",
    "行业": "所属行业|项目行业|行业类别|行业",
    "主体性质": "采购主体性质|采购人性质|采购方性质|单位性质|企业性质|机构性质|主体性质",
    "采购方": "采购单位|采购方|采购人|招标人|询价人|征集人|发包人|邀请方|业主",
    "采购方式": "采购方式|采购模式|采购形式|招标方式|交易方式|征集方式|遴选方式",
    "标的": "采购内容|采购标的|标的类型|采购范围|采购类型|项目类别|项目类型|承包范围|采购需求|服务范围|招标范围",
    "地区": "项目所属地区|项目所在地|建设地点|实施地点|交货地点|服务地点|项目地区|履约地点",
    "规则和标准": "适用规则及标准|适用规则|适用标准|执行标准|适用规范|采购依据|适用制度",
    "评审": "评审办法|评审方法|评标办法|评标方法|评分标准|评分方式|评选办法|成交规则|评审方式|评定方式|评审程序",
    "预算": "项目预算|采购预算|预算金额|预算",
    "最高限价": "最高限价|最高投标限价|控制价|最高报价|报价上限",
    "标包及分包": "标包划分|分包情况|标段划分|分包要求|标包|包号|包件|包别|标段|分标",
    "参与角色": "参与身份|参与角色|响应主体|投标人身份|供应商身份|申请人身份|参与方称谓|响应方称谓|供应商称谓|应答人称谓|申请方称谓",
    "合作关系": "联合体|原厂|代理商|制造商|分包商|分包限制|联合体要求|合作方式",
    "模板": "文件格式|响应格式|指定模板|指定格式|表单格式|文件模板|格式要求|模板",
    "电子平台": "交易平台|采购平台|电子平台|递交平台|投标平台|提交方式|递交方式",
    "匿名": "匿名要求|匿名范围|暗标要求|明暗标|匿名评审|匿名规则",
    "专项活动": "演示要求|样品要求|述标要求|专项活动|答辩要求|测试要求|现场安排",
    "阶段和报价": "资格预审|采购阶段|阶段安排|报价轮次|报价方式|报价要求|评审阶段|谈判轮次",
    "任务阶段": "本轮任务|当前任务|当前编标阶段",
    "文件名称": "递交文件名称|成果文件名|文件名称|文件名|响应文件名称|递交文件|提交文件|成果名称|文件称谓",
    "文件组成": "文件组成|文件构成|规定目录|文件目录|章节顺序|文件结构|响应目录|提交清单",
    "符号定义": "符号说明|图例|标识说明|符号定义|标记说明",
    "否决条件": "否决条件|无效情形|废标条款|淘汰条件|无效响应条件",
}
KEYS = {word: name for name, labels in LABELS.items() for word in labels.split("|")}
KEY_VALUE = re.compile(r"(" + "|".join(sorted(KEYS, key=len, reverse=True)) + r")\s*[:：]\s*")
SIGNALS = {
    "采购方式": r"公开招标|邀请招标|竞争性磋商|竞争性谈判|询价(?:采购)?|询比(?:价)?(?:采购)?|比选(?:采购)?|单一来源(?:采购)?|框架协议(?:采购)?|入围(?:采购)?|企业自主采购|电子竞价|资格预审|(?<![A-Za-z])RF[PQ](?![A-Za-z])",
    "行业": r"行业|能源|医疗|科研|制造|建筑|金融|物流|教育|轨道交通|通信|信息化|物业|环保|装饰|消防",
    "标的": r"拟采购|采购内容为|本项目(?:包括|拟|需|涵盖)|招标范围为|范围包括|标的为|采购.{0,12}(?:设备|耗材|服务|工程|开发|集成)|(?:供货|施工|服务|开发|设备)项目",
    "地区": r"项目位于|项目地在|实施地点为|交货地点为",
    "参与角色": r"申请人|受邀方|应答人|响应人|投标人|供应商|承包人|报价人|参选人|参与人",
    "文件名称": r"提交.{0,12}文件|递交.{0,12}文件|文件命名|命名为",
    "文件组成": r"文件(?:由|包括|须含|应包含)|分册编制|单独成册",
    "主体性质": r"政府机关|事业单位|中央企业|央企|地方国企|国有企业|民营企业|金融机构|银行|证券公司|保险公司|医疗机构|医院|大学|高校|研究院|集团公司",
    "规则和标准": r"适用[《“]|执行[《“]|依据《|(?:GB|DB|JGJ|ISO|IEC)(?:/T)?\s*\d+",
    "评审": r"综合评[分估]|最低评标价|经评审的最低|合格制|排名入围|加权评分|技术.{0,8}最低.{0,6}分|分开评审",
    "预算": r"预算", "最高限价": r"限价|控制价",
    "标包及分包": r"第.{1,6}(?:包|标段)|分(?:为|成).{1,6}包|分包|包件",
    "合作关系": r"联合体|代理商|制造商|原厂|分包商|转包",
    "模板": r"格式见|按照?附[表件]|指定格式|模板|按原表",
    "电子平台": r"平台|客户端|加密上传|电子签章|线上递交|在线提交|解密",
    "匿名": r"暗标|明标|匿名|隐名|不得.{0,10}(?:名称|标识|身份|姓名|标志)",
    "专项活动": r"现场演示|样品|答辩|述标|现场测试|实测|踏勘",
    "阶段和报价": r"资格预审|首次报价|多轮|多阶段|第.{1,4}阶段|(?:二次|最终|最后|分轮|第.{1,4}轮)报价|(?:不|禁止|不得|无需)(?:报|含|附|提交报)价",
    "符号定义": r"[★#△▲◆].{0,12}(?:指|为|表示|代表|视作|系|意味着)|(?:标注|标有|带有).{0,4}[★#△▲◆]",
    "否决条件": r"否决|无效响应|响应无效|不予受理|不通过.{0,6}审查|拒绝其|废标|淘汰|不(?:得)?进入下|不得晋级|实质性要求",
}
HINTS = {key: re.compile(pattern, re.I) for key, pattern in SIGNALS.items()}
STREAMS = {
    "goods": r"货物|设备采购|采购.{0,10}设备|供货|物资|耗材|采购.{0,8}仪器|设备供[应货]|机械设备|医疗设备|服务器及存储",
    "services": r"咨询|物业|后勤|运维|驻场|维保|培训|服务(?!器)|保洁|养护|运输|运营",
    "works": r"施工|工程量清单|工程建设|改造工程|装饰装修|建筑工程|土建",
    "software": r"软件开发|系统开发|定制开发|应用开发|二次开发|代码交付|源代码",
    "integration": r"集成(?!电路)|联调|系统对接|部署迁移",
}
SINGLE = {"项目", "采购方式", "主体性质", "预算", "最高限价", "文件名称", "评审", "文件组成"}
DEFINITION = re.compile(r"(?:标有|标注|带有)?[“「]?([★#△▲◆])[”」]?(?:的?条款|项)?\s*(?:表示|代表|是指|指|为|[仅只]用于|[:：])\s*([^。；;，,]+)")
PHRASES = {
    "文件名称": r"(?:只收|仅收|提交|递交|报送|命名为)\s*《([^》]+)》",
    "参与角色": r"称(?:参与者|参与方|供应商|申请人|应答方)为[“「]?([^。；，、”」\s]+)",
    "文件组成": r"(?:按|依照)[“「‘]([^”」’]+)[”」’](?:的)?顺序",
    "采购方式": r"(?:采用|采取)([^。；，]{1,20}?(?:遴选|征选|竞选|竞价|采购|招标|磋商|谈判))",
}


def lines(block):
    """Use label/value cells as a unit, retaining the source row locator."""
    cells = [str(c.get("text") or "").strip() for c in block.get("cells", [])]
    if len(cells) >= 2 and cells[0].rstrip("：:") in KEYS:
        if len(cells) % 2 == 0 and all(k.rstrip("：:") in KEYS for k in cells[::2]):
            for key, value in zip(cells[::2], cells[1::2]):
                yield key.rstrip("：:") + "：" + value
        else:
            yield cells[0].rstrip("：:") + "：" + " | ".join(cells[1:])
    else:
        yield from block.get("text", "").splitlines()


def candidates(line):
    labels = list(KEY_VALUE.finditer(line))
    explicit = set()
    for i, match in enumerate(labels):
        stop = labels[i + 1].start() if i + 1 < len(labels) else len(line)
        value = line[match.end():stop].strip(" \t；;，,|")
        if value:
            field = KEYS[match[1]]
            explicit.add(field)
            yield field, value, "label"
    for field, pattern in PHRASES.items():
        if field not in explicit:
            for match in re.finditer(pattern, line):
                explicit.add(field)
                yield field, match[1].strip(), "phrase"
    for field, pattern in HINTS.items():
        if field in explicit:
            continue
        if pattern.search(line):
            yield field, line, "clue"


def profile(inventory, project, task):
    if inventory.get("schema_version") != SCHEMA:
        raise ValueError("请使用 read_sources.py 生成的清册")
    fields = {field: [] for field in LABELS}
    review = list(inventory.get("notices", []))
    inputs = []
    definitions, marks = {}, {}
    selected = project.get("sources")
    if selected is not None:
        by_id = {s["id"]: s for s in selected}
        if not by_id or len(by_id) != len(selected):
            raise ValueError("项目来源清单为空或编号重复")
    for source in inventory["sources"]:
        sid = source["source_id"]
        locs = None
        if selected is not None:
            entry = by_id.get(sid)
            if not entry or not current_rule(entry):
                continue
            if scope_issue(entry, project):
                review.append({"source_id": sid, "reason": scope_issue(entry, project)})
                continue
            if entry.get("sha256") and entry["sha256"] != source.get("sha256"):
                raise ValueError(f"{sid} 与项目登记的版本不同，请重新核版")
            locs = entry.get("profile_locs")
            if locs is not None and (not isinstance(locs, list) or not locs or
                                     not set(locs) <= {b["locator"] for b in source["blocks"]}):
                raise ValueError(f"{sid} 画像范围无效，请核对 profile_locs")
        inputs.append({"id": sid, "sha256": source.get("sha256"), "status": source["status"]})
        review.extend(dict(item, source_id=sid) for item in source.get("review_items", []))
        if source["status"] not in {"extracted", "extracted_with_flags"}:
            review.append({"source_id": sid, "reason": "此来源读取不完整，请以原件复核"})
            continue
        for block in source["blocks"]:
            loc = block["locator"]
            if (locs is not None and loc not in locs) or loc.startswith("word/comments"):
                continue
            for line in lines(block):
                for mark in dict.fromkeys(re.findall(r"[★#△▲◆]", line)):
                    marks.setdefault(mark, []).append({"source_id": sid, "locator": loc})
                for match in DEFINITION.finditer(line):
                    definitions.setdefault(match[1], []).append({
                        "source_id": sid, "locator": loc, "value": match[2].strip(), "context": line})
                for field, value, kind in candidates(line.strip()):
                    fields[field].append({"source_id": sid, "locator": loc, "kind": kind, "value": value})
    if selected is not None:
        matched = {item["id"] for item in inputs}
        for entry in selected:
            if current_rule(entry) and entry["id"] not in matched and not scope_issue(entry, project):
                review.append({"source_id": entry["id"], "reason": "在清册中未匹配采购依据编号"})
    if not inputs:
        raise ValueError("未选中采购依据，请核对来源编号、用途及读取范围")
    if task:
        fields["任务阶段"] = [{"kind": "user", "value": task}]
    conflicts = [name for name in fields if name in SINGLE and len(
        {f["value"] for f in fields[name] if f["kind"] in {"label", "phrase"}}) > 1]
    conflicts.extend("符号 " + key for key, rows in definitions.items() if len({r["value"] for r in rows}) > 1)
    unresolved = {mark: places for mark, places in marks.items() if mark not in definitions}
    scope_text = "\n".join(r["value"] for r in (fields["标的"] or fields["项目"]))
    routes = [name for name, pattern in STREAMS.items() if re.search(pattern, scope_text)]
    outlines = {r["value"] for r in fields["文件组成"] if r["kind"] in {"label", "phrase"}}
    sections = []
    if len(outlines) == 1:
        outline = next(iter(outlines))
        delimiter = r"[；;|→\n]" if re.search(r"[；;|→\n]", outline) else r"、"
        if delimiter == "、" and re.match(r"^[一二三四五六七八九十零百\d]+、", outline):
            delimiter = r"[，,、](?=[一二三四五六七八九十零百\d]+、)"
        sections = [s.strip() for s in re.split(delimiter, outline) if s.strip()]
    return {"status": "candidates", "package": project.get("package"), "stage": project.get("stage"),
            "sources": inputs, "fields": fields, "unlocated": [k for k, v in fields.items() if not v],
            "conflicts": conflicts, "review_items": review, "suggested_streams": routes,
            "symbol_candidates": definitions, "unresolved_symbols": unresolved, "section_candidates": sections}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inventory", type=Path)
    parser.add_argument("--project", type=Path, help="按 project.json 的来源角色、编号与可选位置限定本次范围")
    parser.add_argument("--task", help="来自当前用户请求的任务阶段")
    parser.add_argument("--out", type=Path, help="另存新的内部候选画像，默认输出到终端")
    args = parser.parse_args()
    try:
        inventory = json.loads(args.inventory.read_text(encoding="utf-8-sig"))
        project = json.loads(args.project.read_text(encoding="utf-8-sig")) if args.project else {}
        result = profile(inventory, project, args.task)
        payload = json.dumps(result, ensure_ascii=False, indent=2)
        if args.out:
            publish(args.out, ".json", lambda path: path.write_text(payload, encoding="utf-8"))
        else:
            print(payload)
    except (ValueError, KeyError, TypeError, AttributeError, OSError) as exc:
        parser.exit(2, f"画像未生成，请核对输入。{exc}\n")


if __name__ == "__main__":
    main()
