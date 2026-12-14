"""Review this round's documented rules, selected output fields and stale text."""
import argparse
from decimal import Decimal, localcontext
import json
from pathlib import Path
import re
from xml.etree import ElementTree
from zipfile import BadZipFile

from check_package import Audit, InvalidManifest, indexed, number, read_position, string
from read_sources import current_rule, inspect, scope_issue


def is_current_rule(audit, record):
    source = audit.sources.get(string(record.get("source_id")), {})
    return current_rule(source)


def records(value, label):
    if not isinstance(value, list) or not all(isinstance(item, dict) for item in value):
        raise InvalidManifest(f"{label} 须为对象数组")
    return value


def names(value, label):
    if not isinstance(value, list) or not all(string(item) for item in value):
        raise InvalidManifest(f"{label} 须为非空字符串组成的数组")
    return list(dict.fromkeys(item.strip() for item in value))


def field_value(audit, ref):
    """Take the whole field or a unique literal slice. Never infer units or execute a formula."""
    if bool(string(ref.get("source_id"))) == bool(string(ref.get("output_id"))):
        raise ValueError("须指定一个来源或成稿编号")
    source = bool(string(ref.get("source_id")))
    key = string(ref.get("source_id" if source else "output_id"))
    path = audit.files["sources" if source else "outputs"].get(key)
    if not path:
        raise ValueError(f"未找到文件 {key}")
    locator = string(ref.get("read_locator")) or string(ref.get("locator"))
    try:
        value = read_position(path, locator)
    except (OSError, KeyError, IndexError, RuntimeError, ElementTree.ParseError, BadZipFile) as exc:
        raise ValueError(f"{key} {locator} 无法回读") from exc
    for edge in ("prefix", "suffix"):
        if edge in ref:
            token = ref[edge]
            if not isinstance(token, str) or not token or value.count(token) != 1:
                raise ValueError(f"{key} {locator} 的 {edge} 边界不存在或重复")
            value = value.partition(token)[2 if edge == "prefix" else 0]
    if not string(value):
        raise ValueError(f"{key} {locator} 的字段为空或待确认")
    return value.strip()


def compare_fields(audit, groups):
    for index, group in enumerate(records(groups, "consistency")):
        at = string(group.get("name")) or f"consistency[{index}]"
        refs = records(group.get("refs", []), f"{at}.refs")
        if len(refs) < 2:
            audit.flag(at, "至少需要两处可比的字段", "pending")
        observed = {}
        for ref in refs:
            target = ref.get("output_id") or ref.get("source_id")
            field = " / ".join(f"{k}={ref[k]}" for k in ("prefix", "suffix") if k in ref)
            kind = "来源" if ref.get("source_id") else "成稿"
            position = f"{kind} {target} {ref.get('read_locator') or ref.get('locator')} {field}".rstrip()
            try:
                raw = field_value(audit, ref)
                value = number(raw) if group.get("numeric") is True else raw
                if value is None:
                    raise ValueError("请核对单位，并定位到单一数值")
                if position in observed:
                    audit.flag(at, f"{position} 重复登记，请给出独立位置", "pending")
                observed[position] = value
            except ValueError as exc:
                audit.flag(at, f"{position} 待核，{exc}", "pending")
        if len(set(observed.values())) > 1:
            details = "，".join(f"{key} 为 {v}" for key, v in observed.items())
            audit.flag(at, f"各处记载不一致，{details}")


def find_legacy(audit, terms):
    terms = names(terms, "legacy_terms")
    if not terms:
        return
    targets = {k: p for k, p in audit.files["outputs"].items() if audit.outputs[k].get("role") != "internal"}
    if not targets:
        audit.flag("legacy_terms", "缺少可查找历史用语的成稿", "pending")
    for key, path in targets.items():
        result = inspect(path)
        for value in [dict(locator="文件名", text=path.name), *result["blocks"]]:
            for term in terms:
                if term.casefold() in value["text"].casefold():
                    audit.flag(f"{key} {value['locator']}", f"发现旧项目用语“{term}”，请核对是否为本次合法引用", "pending")
        if result["review_items"]:
            audit.flag(key, f"旧项目信息检查仅覆盖可读文字，另有 {len(result['review_items'])} 处需查原件", "pending")


def corroborate(audit, record, at):
    excerpt = string(record.get("excerpt"))
    origin = audit.sources.get(string(record.get("source_id")), {})
    issue = scope_issue(origin, audit.manifest) or scope_issue(record, audit.manifest)
    if issue:
        audit.flag(at, issue)
        return False
    try:
        if not string(record.get("source_id")) or not excerpt:
            raise ValueError("缺少依据文件或原文摘录")
        actual = field_value(audit, record)
        if excerpt not in actual:
            raise ValueError("原位未找到摘录，请核实生效版本和位置")
    except ValueError as exc:
        audit.flag(at, str(exc), "pending")
        return False
    return True


def check_basis(audit, key, gate=False):
    req = audit.requirements.get(key)
    at = f"requirements.{key}"
    if not req or req.get("scope") != "applicable":
        audit.flag(at, "评审引用的条款缺失或适用性待核", "pending")
        return
    if not is_current_rule(audit, req):
        audit.flag(at, "评审条款缺少本轮有效的采购文件依据", "pending")
        return
    before = len(audit.findings)
    audit.check_requirement(at, req)
    if gate and req.get("status") == "negative" and len(audit.findings) == before + 1:
        audit.findings.pop()
        audit.flag(at, "本轮登记的独立门槛存在负偏离，须核对条款后果")


def scoring(audit, rules, result):
    weighted = result["method"] == "weighted"
    items = records(rules.get("items", []), "evaluation.items")
    if not items:
        audit.flag("evaluation.items", "缺本阶段评分明细", "pending")
        return
    total = Decimal(0)
    weights = Decimal(0)
    seen = set()
    for i, item in enumerate(items):
        at = f"evaluation.items[{i}]"
        key = string(item.get("requirement_id"))
        if not key or key in seen:
            audit.flag(at, "评分条款编号缺失或重复，请拆分独立评分点并核对计次上限", "pending")
            continue
        seen.add(key)
        check_basis(audit, key)
        score, maximum, weight = (number(item.get(k)) for k in ("score", "max", "weight"))
        if maximum is None or maximum <= 0 or score is None or not 0 <= score <= maximum:
            audit.flag(at, f"{key} 缺可靠的分值或超出本项范围", "pending")
            continue
        if "min" in item:
            minimum = number(item["min"])
            if minimum is None or not 0 <= minimum <= maximum:
                audit.flag(at, f"{key} 评审门槛待核", "pending")
            elif score < minimum:
                audit.flag(at, f"{key} 模拟分 {score} 低于该项门槛 {minimum}")
        if weighted:
            if weight is None or not 0 <= weight <= 100:
                audit.flag(at, f"{key} 百分比权重待核", "pending")
                continue
            weights += weight
            total += score * weight / maximum
        elif "weight" in item:
            audit.flag(at, "直接加分的条目带有权重，请核实计分方法", "pending")
        else:
            total += score
    if weighted and weights != 100:
        audit.flag("evaluation.items", f"已登记百分比权重合计 {weights}，请对照本轮完整规则", "pending")
    if not audit.findings:
        result["score"] = str(total)


def ranking(audit, rules, result):
    lowest = result["method"] == "lowest"
    cutoff = 1 if lowest else rules.get("cutoff")
    direction = "asc" if lowest else rules.get("direction")
    if rules.get("complete") is not True or direction not in ("asc", "desc") or type(cutoff) is not int or cutoff < 1:
        audit.flag("evaluation", "候选范围、入围名额或排序方向待核，暂不排名", "pending")
        return
    eligible = {}
    for key, candidate in indexed(rules.get("candidates", []), "evaluation.candidates").items():
        at = f"evaluation.candidates.{key}"
        if not corroborate(audit, candidate, at):
            continue
        excerpt = candidate["excerpt"]
        if (not re.search(r"(?<![A-Za-z0-9])" + re.escape(key) + r"(?![A-Za-z0-9])", excerpt)
                or type(candidate.get("eligible")) is not bool):
            audit.flag(at, "候选人标识或评审资格待核", "pending")
            continue
        if candidate["eligible"]:
            value = number(candidate.get("value"))
            readings = re.findall(r"(?<![\w.,])[-+]?\d+(?:\.\d+)?(?![\d.,])", excerpt, flags=re.ASCII)
            if value is None or not any(number(token) == value for token in readings):
                audit.flag(at, "请核准同一轮的评审价或分值，并在摘录中标出原值", "pending")
                continue
            eligible[key] = value
    if not eligible:
        audit.flag("evaluation.candidates", "缺少已核准的合格候选数据", "pending")
    if audit.findings:
        return
    ordered = sorted(eligible, key=eligible.get, reverse=direction == "desc")
    if cutoff < len(ordered) and eligible[ordered[cutoff-1]] == eligible[ordered[cutoff]]:
        audit.flag("evaluation.candidates", "入围边界同值，请按项目的并列处理规则复核", "pending")
    else:
        result["shortlist"] = ordered[:cutoff]


def evaluate(data, root):
    if not isinstance(data, dict):
        raise InvalidManifest("顶层应为对象")
    audit = Audit(data, root, read_evidence=True)
    audit.files_check()
    compare_fields(audit, data.get("consistency", []))
    find_legacy(audit, data.get("legacy_terms", []))
    result = {}
    if "evaluation" in data:
        rules = data["evaluation"]
        if not isinstance(rules, dict):
            raise InvalidManifest("evaluation 应为对象")
        method = string(rules.get("method"))
        result["method"] = method
        if not is_current_rule(audit, rules):
            audit.flag("evaluation.source_id", "请引用本轮有效采购文件中的评审规则", "pending")
        elif corroborate(audit, rules, "evaluation"):
            gates = names(rules.get("gates", []), "evaluation.gates")
            for key in gates:
                check_basis(audit, key, gate=True)
            if method in ("weighted", "points"):
                scoring(audit, rules, result)
            elif method in ("lowest", "ranking"):
                ranking(audit, rules, result)
            elif method == "qualified":
                if not gates:
                    audit.flag("evaluation.gates", "需逐条列出合格条件", "pending")
                if not audit.findings:
                    result["checked_gates"] = gates
            else:
                audit.flag("evaluation.method", "请按本阶段原文人工复算并列明判断依据", "pending")
    elif not data.get("consistency") and not data.get("legacy_terms"):
        audit.flag("evaluation", "尚未登记拟复核的规则、字段或历史用语", "pending")
    audit.findings.sort(key=lambda f: f["level"] != "blocker")
    return {"status": "review" if audit.findings else "checked", "simulation": result,
            "scope": "仅核对本轮登记的规则摘录、输入与可读位置，模拟结果供内部复核。",
            "findings": audit.findings}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", type=Path)
    path = parser.parse_args().manifest.resolve()
    try:
        with localcontext() as context:
            context.prec = 80
            report = evaluate(json.loads(path.read_text("utf-8-sig"), parse_float=Decimal), path.parent)
    except (OSError, ValueError, RecursionError, ArithmeticError) as exc:
        print(json.dumps({"status": "invalid", "error": str(exc)}, ensure_ascii=False))
        return 2
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 1 if report["findings"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
