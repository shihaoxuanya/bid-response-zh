"""Cross-check an extraction inventory against the agent's recorded reading decisions."""
import argparse
import hashlib
import json
from pathlib import Path
import sys

from read_sources import PROCUREMENT, current_rule


def load(path):
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError(f"{path.name} 应为 JSON 对象")
    return data


def rows(obj, key):
    value = obj.get(key)
    if not isinstance(value, list) or any(not isinstance(x, dict) for x in value):
        raise ValueError(f"{key} 应为对象列表")
    return value


def index(seq, field):
    result = {}
    for row in seq:
        key = row.get(field)
        if not isinstance(key, str) or not key.strip() or key in result:
            raise ValueError(f"{field} 缺失或重复：{key}")
        result[key] = row
    return result


def audit(inventory, project, root):
    if inventory.get("schema_version") != "bid-response-zh.sources.v1":
        raise ValueError("输入应为 read_sources.py 生成的来源清册")
    raw = index(rows(inventory, "sources"), "source_id")
    sources = index(rows(project, "sources"), "id")
    reqs = index(rows(project, "requirements"), "id")
    decisions = rows(project, "source_reviews")
    findings = []
    for notice in inventory.get("notices", []):
        findings.append({"source":notice.get("path"),"message":notice.get("reason") or "目录读取事项待核"})
    covered_refs = set()
    expected = {}
    counted = set()
    flags = {}
    matched_raw = set()
    results = {"采购来源数":0,"来源位置数":0,"已登记去向":0}
    def flag(source, msg, locator=""):
        findings.append({"source":source, "locator":locator, "message":msg})
    for sid, source in sources.items():
        path = (root / source.get("path", "")).resolve()
        saved = source.get("sha256")
        positions = [r for r in raw.values() if Path(r["path"]).resolve() == path]
        if sid in raw:
            item = raw[sid]
        elif len(positions) == 1:
            item = positions[0]
        else:
            matches = [r for r in raw.values() if saved and r.get("sha256") == saved]
            item = matches[0] if len(matches)==1 else None
        role = source.get("role")
        if item:
            matched_raw.add(item["source_id"])
        if role not in PROCUREMENT:
            if role not in {"evidence","historical","quote","company","reference","proof","approved_price","price","draft","evaluation_record"}:
                flag(sid, "来源角色待确认；请明确其是否属于采购依据")
            continue
        if not current_rule(source):
            if not source.get("superseded_by") and not source.get("reason"):
                flag(sid, "请记录整份依据失效的原因或替代来源")
            if source.get("superseded_by") and not current_rule(sources.get(source["superseded_by"], {})):
                flag(sid, "未找到有效替代依据，须核实变更范围")
            continue
        results["采购来源数"] += 1
        if not item:
            flag(sid, "本轮有效采购依据未在读取清册中定位")
            continue
        if not path.is_relative_to(root) or not path.is_file():
            flag(sid, "本轮目录缺少此来源副本")
        else:
            with path.open("rb") as handle:
                current=hashlib.file_digest(handle, "sha256").hexdigest() if hasattr(hashlib, "file_digest") else stream_hash(handle)
            if current != item.get("sha256") or current != saved:
                flag(sid, "已登记版本与现有来源未核对或已变化，须重新确认阅读记录")
        if item.get("status") in ("changed_during_read","read_error","partial_error","pending"):
            flag(sid, "读取不完整。以可读原件重新建立清册，或在交付时披露限制")
        units = {v["locator"] for v in rows(item, "blocks")}
        for f in rows(item,"review_items"):
            units.add(f["locator"])
            flags.setdefault((sid,f["locator"]),[]).append(f["reason"])
        if not units:
            flag(sid, "没有可核对的来源单元")
        expected[sid] = units
    for k in raw.keys()-matched_raw:
        flag(k, "未登记来源用途，请确认是本轮依据、证明还是历史材料")
    if not expected:
        flag("sources","缺少可核对的采购依据")
    seen=set()
    for row in decisions:
        sid,state=row.get("source_id"),row.get("state")
        locs=row.get("locators",[row.get("locator")])
        ids=row.get("requirement_ids",[])
        if not isinstance(locs,list) or not locs or not all(isinstance(l,str) and l for l in locs):
            raise ValueError("source_reviews 需要 locator 或非空 locators")
        if not isinstance(ids,list) or not all(isinstance(i,str) for i in ids):
            raise ValueError("requirement_ids 应为编号列表")
        for loc in locs:
            key=(sid,loc)
            if key in seen or loc not in expected.get(sid,set()):
                flag(sid,"重复核阅记录或未匹配的原文位置",loc)
                continue
            seen.add(key)
            if state=="pending":
                flag(sid,row.get("reason") or "尚待核阅",loc)
                continue
            if state=="mapped":
                if not ids or any(i not in reqs for i in ids):
                    flag(sid,"未映射到有效条款编号",loc)
                    continue
                all_linked=True
                for rid in ids:
                    req=reqs[rid]
                    other=req.get("additional_sources",[])
                    if not isinstance(other,list) or any(not isinstance(x,dict) for x in other):
                        raise ValueError("additional_sources 应为含 source_id 和 locator 的对象列表")
                    origins=[req, *other]
                    linked=False
                    for origin in origins:
                        anchors=origin.get("source_locs",[origin.get("locator")])
                        if not isinstance(anchors,list):
                            raise ValueError("source_locs 应为清册位置列表")
                        if origin.get("source_id")==sid and loc in anchors:
                            linked=True
                    if not linked:
                        all_linked=False
                        flag(sid,f"{rid} 的条款记录没有此原文位置",loc)
                    else:
                        covered_refs.add(rid)
                if not all_linked:
                    continue
            elif state not in {"background","not_applicable"} or not str(row.get("reason") or "").strip() or ids:
                flag(sid,"需有背景/不适用理由，或关联条款",loc)
                continue
            if key in flags and not str(row.get("inspection") or "").strip():
                flag(sid,"抽取器标出的原件疑点需填写原位核阅记录："+"；".join(flags[key]),loc)
                continue
            counted.add(key)
    for sid,units in expected.items():
        for loc in sorted(units):
            if (sid,loc) not in seen:
                flag(sid,"来源位置无处理去向",loc)
        results["来源位置数"] += len(units)
    for rid in reqs.keys()-covered_refs:
        flag(rid,"未从采购来源核阅记录反向关联到此条款")
    results["已登记去向"]=len(counted)
    return {"scope":"仅核对清册和底账的映射、版本及待核记录；仍需阅读原件判断语义是否完整。","counts":results,"findings":findings}


def stream_hash(handle):
    h=hashlib.sha256()
    for chunk in iter(lambda:handle.read(1048576),b""):
        h.update(chunk)
    return h.hexdigest()


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("inventory",type=Path)
    p.add_argument("project",type=Path)
    args=p.parse_args()
    try:
        result=audit(load(args.inventory),load(args.project),args.project.resolve().parent)
    except (ValueError,TypeError,KeyError,OSError) as exc:
        p.exit(2,str(exc)+"\n")
    print(json.dumps(result,ensure_ascii=False,indent=2))
    return 1 if result["findings"] else 0


if __name__=="__main__":
    sys.exit(main())

