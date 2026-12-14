"""Cross-check a tender response manifest. Standard library only, Python 3.9+."""

import argparse
import hashlib
import json
import operator
import posixpath
import re
import sys
import zipfile
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_DOWN, ROUND_HALF_EVEN, ROUND_HALF_UP, localcontext
from pathlib import Path, PureWindowsPath
from xml.etree import ElementTree as ET

from read_sources import current_rule, hash_file, scope_issue, word_flow, word_text


OPS = {">=": operator.ge, ">": operator.gt, "<=": operator.le, "<": operator.lt, "=": operator.eq}
ROUNDS = {"half_up": ROUND_HALF_UP, "half_even": ROUND_HALF_EVEN, "down": ROUND_DOWN}
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


class InvalidManifest(ValueError):
    pass


def string(value):
    result = value.strip() if isinstance(value, str) else ""
    return "" if result.lower() in {"unknown", "未知", "待确认", "待补充"} else result


def number(value):
    if isinstance(value, bool) or value is None:
        return None
    try:
        result = Decimal(str(value).strip())
    except (InvalidOperation, ValueError):
        return None
    if not result.is_finite() or len(result.as_tuple().digits) > 35 or abs(result.as_tuple().exponent) > 35:
        return None
    return result


def day(value):
    try:
        return date.fromisoformat(value) if re.fullmatch(r"\d{4}-\d{2}-\d{2}", string(value)) else None
    except ValueError:
        return None


def indexed(items, label):
    if not isinstance(items, list):
        raise InvalidManifest(f"{label} 应为数组")
    result = {}
    for i, item in enumerate(items):
        key = string(item.get("id")) if isinstance(item, dict) else ""
        if not key or key in result:
            raise InvalidManifest(f"{label}[{i}].id 缺失或重复：{key}")
        result[key] = item
    return result


def safe_path(root, raw):
    name = string(raw)
    win = PureWindowsPath(name)
    if not name or win.drive or win.root or ".." in win.parts or ":" in name or "\x00" in name:
        raise ValueError("路径必须是项目目录内的相对路径")
    path = (root / Path(*win.parts)).resolve()
    if root not in path.parents:
        raise ValueError("路径越出项目目录或指向目录自身")
    return path


def read_position(path, locator):
    """Read small factual fields, never execute workbook formulas or macros."""
    suffix = path.suffix.lower()
    locator = re.sub(r"^line\[([1-9]\d*)\]$", r"line:\1", locator)
    locator = re.sub(r"^PDF:p([1-9]\d*)$", r"pdf:p:\1", locator)
    page = re.fullmatch(r"pdf:p:([1-9]\d*)", locator)
    if page and suffix == ".pdf":
        try:
            from pypdf import PdfReader
            with path.open("rb") as stream:
                return PdfReader(stream).pages[int(page[1])-1].extract_text() or ""
        except Exception as exc:
            raise ValueError("PDF 页无法自动读取，请回读渲染后的原页") from exc
    line = re.fullmatch(r"line:([1-9]\d*)", locator)
    if line and suffix in {".txt", ".md", ".csv", ".tsv"}:
        idx = int(line[1])
        with path.open(encoding="utf-8-sig") as stream:
            for n, value in enumerate(stream, 1):
                if n == idx:
                    return value.strip()
        raise ValueError("指定文本行不存在")
    para = re.fullmatch(r"docx:p:([1-9]\d*)", locator)
    cell = re.fullmatch(r"docx:t([1-9]\d*):r([1-9]\d*):c([1-9]\d*)", locator)
    block = re.fullmatch(r"word/document\.xml/block\[([1-9]\d*)\](?:/row\[([1-9]\d*)\])?", locator)
    excel = re.fullmatch(r"(?:xlsx:)?(.+)!([A-Z]{1,3}[1-9]\d*)", locator)
    if not ((suffix == ".docx" and (para or cell or block)) or (suffix == ".xlsx" and excel)):
        raise ValueError("该文件类型或定位式需人工回读")
    with zipfile.ZipFile(path) as package:
        def xml(member):
            if package.getinfo(member).file_size > 32 * 1024 * 1024:
                raise ValueError("该 XML 部件过大，需人工回读")
            return ET.fromstring(package.read(member))

        if suffix == ".docx":
            body = xml("word/document.xml").find("w:body", NS)
            if body is None:
                raise ValueError("Word 正文缺失")
            if block:
                node = list(word_flow(body))[int(block[1]) - 1]
                if block[2]:
                    row = node.findall("w:tr", NS)[int(block[2]) - 1]
                    return " | ".join("\n".join(word_text(p) for p in word_flow(tc) if p.tag.endswith("}p"))
                                      for tc in row.findall("w:tc", NS))
                if not node.tag.endswith("}p"):
                    raise ValueError("请定位到具体表行")
                return word_text(node)
            if para:
                element = body.findall("w:p", NS)[int(para[1]) - 1]
            else:
                table = body.findall("w:tbl", NS)[int(cell[1]) - 1]
                row = table.findall("w:tr", NS)[int(cell[2]) - 1]
                element = row.findall("w:tc", NS)[int(cell[3]) - 1]
            return "".join(node.text or "" for node in element.findall(".//w:t", NS))

        sheets = xml("xl/workbook.xml").findall("s:sheets/s:sheet", NS)
        for sheet in sheets:
            if sheet.get("name") == excel[1]:
                rid = sheet.get("{%s}id" % NS["r"])
                break
        else:
            raise ValueError("工作表不存在")
        for rel in xml("xl/_rels/workbook.xml.rels"):
            if rel.get("Id") == rid and rel.get("TargetMode") != "External":
                target = rel.get("Target", "")
                member = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
                break
        else:
            raise ValueError("工作表关联不存在")
        field = xml(member).find(f".//s:sheetData/s:row/s:c[@r='{excel[2]}']", NS)
        if field is None or field.find("s:f", NS) is not None:
            raise ValueError("单元格缺失或含公式，需用重算后的文件人工核对")
        if field.get("t") == "inlineStr":
            return "".join(node.text or "" for node in field.findall(".//s:t", NS))
        value = field.findtext("s:v", "", NS)
        if field.get("t") == "s":
            if not value.isdigit():
                raise ValueError("共享字符串索引无效")
            entry = xml("xl/sharedStrings.xml").findall("s:si", NS)[int(value)]
            return "".join(node.text or "" for node in entry.findall(".//s:t", NS))
        return value


class Audit:
    def __init__(self, manifest, root, read_evidence=False):
        self.manifest = manifest
        self.root = root
        self.read_evidence = read_evidence
        self.findings = []
        self.sources = indexed(manifest.get("sources"), "sources")
        self.outputs = indexed(manifest.get("outputs"), "outputs")
        self.evidence = indexed(manifest.get("evidence"), "evidence")
        self.requirements = indexed(manifest.get("requirements"), "requirements")
        self.files = {"sources": {}, "outputs": {}}
        self.as_of = day(manifest.get("as_of"))

    def flag(self, place, message, level="blocker"):
        self.findings.append({"level": level, "at": place, "message": message})

    def files_check(self):
        if not self.sources:
            self.flag("sources", "未列入采购依据")
        if not self.outputs:
            self.flag("outputs", "尚未建立交付清单", "pending")
        known = {}
        for group, records in (("sources", self.sources), ("outputs", self.outputs)):
            for key, rec in records.items():
                at = f"{group}.{key}"
                try:
                    path = safe_path(self.root, rec.get("path"))
                    if not path.is_file() or not path.stat().st_size:
                        self.flag(at, f"缺少独立文件或文件为空：{rec.get('path')}")
                        continue
                    stat = path.stat()
                    identity = (stat.st_dev, stat.st_ino) if stat.st_ino else path
                    if identity in known:
                        self.flag(at, f"与 {known[identity]} 指向同一文件，检查交付清单")
                    known[identity] = at
                    if rec.get("sha256") and rec["sha256"] != hash_file(path):
                        self.flag(at, "文件与登记版本不一致，请重新确认条款、证据或成稿位置")
                    self.files[group][key] = path
                except (ValueError, OSError, RuntimeError) as exc:
                    self.flag(at, f"路径无效：{exc}")
                if not string(rec.get("role")):
                    self.flag(at + ".role", "未登记文件角色", "pending")
        for key, out in self.outputs.items():
            source = string(out.get("source_id"))
            if (source or out.get("role") == "attachment") and source not in self.files["sources"]:
                self.flag(f"outputs.{key}.source_id", "缺少可定位的附件或模板来源")
        if self.manifest.get("delivery_dir") is None:
            return
        try:
            folder = safe_path(self.root, self.manifest["delivery_dir"])
            if not folder.is_dir():
                self.flag("delivery_dir", "交付目录不存在")
                return
            declared = set()
            for key, path in self.files["outputs"].items():
                internal = self.outputs[key].get("role") == "internal"
                if (folder in path.parents) == internal:
                    self.flag(f"outputs.{key}", "内部文件进入交付目录或交付件未放入交付目录")
                if not internal:
                    declared.add(path)
            for entry in folder.rglob("*"):
                if entry.is_symlink():
                    self.flag("delivery_dir", f"交付目录含链接，需核对：{entry.relative_to(folder)}")
                elif entry.is_file() and entry.resolve() not in declared:
                    self.flag("delivery_dir", f"盘上文件未列为交付件：{entry.relative_to(folder)}")
        except (OSError, ValueError, RuntimeError) as exc:
            self.flag("delivery_dir", str(exc))

    def requirements_check(self):
        if not self.requirements:
            self.flag("requirements", "尚未提取条款", "pending")
        if self.manifest.get("as_of") is not None and self.as_of is None:
            self.flag("as_of", "已提供的基准日期格式待核 YYYY-MM-DD", "pending")
        for key, item in self.evidence.items():
            at = "evidence." + key
            if string(item.get("source_id")) not in self.files["sources"] or not string(item.get("locator")):
                self.flag(at, "证据缺少实际来源文件或页码/位置")
            for field in ("valid_from", "valid_until"):
                if item.get(field) is not None and day(item[field]) is None:
                    self.flag(at + "." + field, "有效期格式不明，需复核", "pending")
            start, end = day(item.get("valid_from")), day(item.get("valid_until"))
            if start and end and start > end:
                self.flag(at, "有效期起日迟于止日")
        for key, req in self.requirements.items():
            self.check_requirement("requirements." + key, req)

    def check_requirement(self, at, req):
        if string(req.get("source_id")) not in self.files["sources"] or not string(req.get("locator")):
            self.flag(at + ".source_id", "条款无有效原文件或原文位置")
        scope = req.get("scope") if isinstance(req.get("scope"), str) else ""
        status = string(req.get("status"))
        if scope == "not_applicable":
            if status != "not_applicable" or not string(req.get("scope_reason")):
                self.flag(at, "不适用须记录不适用状态及项目依据")
            return
        if scope == "unknown":
            self.flag(at, "适用范围待确认", "pending")
            if status not in {"pending", "missing", "conflict"}:
                self.flag(at, "范围未明却已有肯定、否定或不适用结论")
            return
        if scope != "applicable":
            self.flag(at + ".scope", "未登记有效的适用范围")
            return
        source = self.sources.get(string(req.get("source_id")), {})
        if not current_rule(source) or scope_issue(source, self.manifest):
            self.flag(at + ".source_id", "适用条款缺少本轮有效采购依据，请核实版本与来源用途")
        if status not in {"met", "negative", "missing", "conflict", "pending"}:
            self.flag(at + ".status", "状态无效")
            return
        if status != "met":
            level = "blocker" if status == "negative" and req.get("criticality") == "mandatory" else "pending"
            self.flag(at, f"条款状态为 {status}，需确认处置", level)
        basis = req.get("basis", "evidence")
        if basis == "response":
            if req.get("criterion") or req.get("validity_required") is True:
                self.flag(at + ".basis", "含事实指标或证照有效期的条款须核对证明材料")
            if status == "met" and not (string(req.get("response")) and string(req.get("destination"))):
                self.flag(at, "编排等回应需登记响应及落点")
            return
        if basis != "evidence":
            self.flag(at + ".basis", "只支持 evidence 或 response")
            return
        crit = req.get("criterion", {})
        if not isinstance(crit, dict):
            self.flag(at + ".criterion", "指标应为对象")
            return
        subject = string(crit.get("subject", self.manifest.get("subject")))
        as_of = day(crit["as_of"]) if "as_of" in crit else self.as_of
        if "as_of" in crit and as_of is None:
            self.flag(at + ".criterion.as_of", "条款的核验基准日待明确", "pending")
        numeric = any(k in crit for k in ("op", "value", "unit", "metric"))
        model = string(crit.get("model", self.manifest.get("model") if numeric else None))
        if ("model" in crit or crit.get("model_required") is True) and not model:
            self.flag(at + ".criterion.model", "本条所投型号待确定", "pending")
            if status in {"met", "negative"}:
                self.flag(at, "型号未确定却给出确定结论")
            return
        op, threshold, unit = string(crit.get("op")), number(crit.get("value")), string(crit.get("unit"))
        if numeric and (op not in OPS or threshold is None or not unit):
            self.flag(at + ".criterion", "参数比较须填写有效的运算符、阈值及单位")
            return
        ids = req.get("evidence_ids", [])
        if not isinstance(ids, list) or not all(isinstance(eid, str) for eid in ids):
            self.flag(at + ".evidence_ids", "证据 ID 应为字符串数组")
            return
        verdicts = []
        observed = set()
        for eid in ids:
            ev = self.evidence.get(eid)
            loc = f"{at}.evidence_ids[{eid}]"
            if ev is None:
                self.flag(loc, "证据 ID 未登记")
                continue
            origin = self.sources.get(string(ev.get("source_id")), {})
            issue = scope_issue(ev, self.manifest) or scope_issue(origin, self.manifest)
            if issue:
                self.flag(loc, issue)
                continue
            if status not in {"met", "negative"}:
                continue
            if not subject or subject != string(ev.get("subject")):
                self.flag(loc, "证明主体未知或与本条需要的主体不一致")
                continue
            if model and model != string(ev.get("model")):
                self.flag(loc, "材料型号与选定型号不一致")
                continue
            for field, label in (("version", "版本"), ("person", "人员"), ("item", "标的")):
                if crit.get(field) and crit[field] != ev.get(field):
                    self.flag(loc, f"证明的{label}缺失或与本条要求不符")
            if self.read_evidence:
                self.check_excerpt(loc, ev, model, numeric)
            if any(ev.get(f) is not None and day(ev[f]) is None for f in ("valid_from", "valid_until")):
                self.flag(loc, "材料有效期未核清")
                continue
            start, end = day(ev.get("valid_from")), day(ev.get("valid_until"))
            if req.get("validity_required") is True and not end:
                self.flag(loc, "本条需核实有效期，但未登记有效止日", "pending")
                continue
            if (start or end) and (not as_of or (start and as_of < start) or (end and as_of > end)):
                self.flag(loc, "材料在适用基准日未生效、已过期或基准日未知")
                continue
            if numeric:
                value = number(ev.get("value"))
                if value is None or string(ev.get("unit")) != unit or (crit.get("metric") and crit["metric"] != ev.get("metric")):
                    self.flag(loc, "参数值缺失、指标不匹配或单位需换算复核")
                    continue
                observed.add(value)
                verdicts.append(OPS[op](value, threshold))
            else:
                verdicts.append(True)
        if status in {"met", "negative"} and not verdicts:
            self.flag(at, "确定结论缺少适用材料")
        if numeric and verdicts and (len(observed) > 1 or (status == "met") != verdicts[0]):
            self.flag(at + ".criterion", "所引数值相互矛盾或与响应结论不一致")

    def check_excerpt(self, place, ev, model, numeric):
        """Corroborate quoted source text; support explicit inspection of visual evidence."""
        path = self.files["sources"].get(string(ev.get("source_id")))
        excerpt = string(ev.get("excerpt"))
        if not path or not excerpt:
            self.flag(place, "缺少实际原件或可复查的证据摘录", "pending")
            return
        locator = string(ev.get("read_locator")) or string(ev.get("locator"))
        try:
            actual = read_position(path, locator)
            if not actual.strip():
                raise ValueError("原位未取得文本")
        except (ValueError, OSError, KeyError, IndexError, RuntimeError, ET.ParseError, zipfile.BadZipFile):
            visual = ev.get("visual_check")
            if not isinstance(visual, dict) or not all(string(visual.get(k)) for k in ("locator", "observed", "source_sha256")):
                self.flag(place, "请对照图像或复杂原页填写 visual_check 及当前原件散列", "pending")
                return
            digest = hashlib.sha256()
            with path.open("rb") as stream:
                for chunk in iter(lambda: stream.read(1048576), b""):
                    digest.update(chunk)
            if visual["source_sha256"].lower() != digest.hexdigest() or visual["locator"] != ev.get("locator"):
                self.flag(place, "原页目视记录的文件版本或位置已变化", "pending")
                return
            actual = visual["observed"]
        squeeze = lambda text: "".join(text.split())
        if squeeze(excerpt) not in squeeze(actual):
            self.flag(place, "引用位置未找到证据摘录，请核对页码、产品和原文")
            return
        if model:
            # Avoid matching X24 inside X240. Chinese text can adjoin an identifier.
            pattern = r"(?<![A-Za-z0-9])" + re.escape(model) + r"(?![A-Za-z0-9])"
            if not re.search(pattern, excerpt, flags=re.IGNORECASE):
                self.flag(place, "证据摘录未含完整所投型号；核对型号行、表头或配套页", "pending")
        if numeric:
            unit = string(ev.get("unit"))
            amount = number(ev.get("value"))
            if unit and amount is not None:
                # Only compare an adjacent value and unit. Split headings need a visual check.
                pattern = r"(?<![A-Za-z0-9.,])([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*" + re.escape(unit)
                readings = [number(v.replace(",", "")) for v in re.findall(pattern, excerpt)]
                if amount not in readings:
                    self.flag(place, "摘录未出现登记值与单位的组合，请复核实际数值及所属列", "pending")

    def amount_at(self, place, path, locator, expected):
        if path is None or expected is None:
            self.flag(place, "文件或待核金额缺失")
            return
        try:
            raw = read_position(path, string(locator))
            match = re.fullmatch(r"\s*(?:人民币|[¥￥$€])?\s*([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*(?:元)?\s*", raw)
            if not match:
                raise ValueError("定位字段并非单一数值")
            if number(match[1].replace(",", "")) != expected:
                self.flag(place, f"文件实际值 {match[1]} 与底账值 {expected} 不一致")
        except (ValueError, OSError, KeyError, IndexError, RuntimeError, ET.ParseError, zipfile.BadZipFile) as exc:
            self.flag(place, f"无法自动回读，需核验：{exc}", "pending")

    def check_ceiling(self, q, total):
        """Only compare a documented, same-currency overall limit for this round."""
        cap = q["ceiling"]
        if not isinstance(cap, dict):
            raise InvalidManifest("quote.ceiling 应为对象")
        key = string(cap.get("source_id"))
        origin = self.sources.get(key, {})
        value, op = number(cap.get("value")), string(cap.get("op"))
        at = "quote.ceiling"
        if not current_rule(origin) or scope_issue(origin, self.manifest) or scope_issue(cap, self.manifest):
            self.flag(at, "总价限价缺本轮有效的采购依据")
        elif value is None or total is None or op not in {"<", "<="} or not string(cap.get("currency")) or cap["currency"] != q.get("currency"):
            self.flag(at, "请核实总价限价、边界条件及同口径币种", "pending")
        else:
            self.amount_at(at, self.files["sources"].get(key), string(cap.get("read_locator") or cap.get("locator")), value)
            if not OPS[op](total, value):
                self.flag(at, f"本轮总价 {total} 不符合登记的限价条件 {op} {value}，请核实适用口径")

    def quote_check(self):
        q = self.manifest.get("quote")
        required = self.manifest.get("price_required")
        if self.manifest.get("price_forbidden") is True:
            if required is True or q is not None or any(o.get("role") == "quote" for o in self.outputs.values()):
                self.flag("quote", "本轮禁止报价，请核对交付件、轮次及报价设置")
        if required is not True and required is not False:
            self.flag("price_required", "本标包本轮是否要求报价待确认", "pending")
        if q is None:
            if required is True:
                self.flag("quote", "本轮须报价，报价依据或底账尚缺", "pending")
            return
        if not isinstance(q, dict):
            raise InvalidManifest("quote 应为对象")
        scale, rounding, aggregation = q.get("scale"), string(q.get("rounding")), string(q.get("aggregation"))
        if type(scale) is not int or not 0 <= scale <= 8 or rounding not in ROUNDS or aggregation not in {"line_then_sum", "sum_then_round"}:
            self.flag("quote", "精度、舍入方式或汇总口径不明，无法核算")
            return
        if not string(q.get("round")) or not string(q.get("currency")):
            self.flag("quote", "缺报价轮次或币种")
        source = self.files["sources"].get(string(q.get("source_id")))
        if source is None:
            self.flag("quote.source_id", "缺少本轮报价依据文件")
        origin = self.sources.get(string(q.get("source_id")), {})
        issue = scope_issue(origin, self.manifest) or scope_issue(q, self.manifest)
        if issue:
            self.flag("quote.source_id", issue)
        lines = indexed(q.get("lines"), "quote.lines")
        if not lines:
            self.flag("quote.lines", "本轮未列报价明细", "pending")
        quantum = Decimal(1).scaleb(-scale)
        def rounded(value):
            return value.quantize(quantum, rounding=ROUNDS[rounding])

        with localcontext() as ctx:
            ctx.prec = 180
            calculated = {}
            raw_sum = Decimal(0)
            for key, row in lines.items():
                at = f"quote.lines.{key}"
                qty, unit, amount = (number(row.get(f)) for f in ("qty", "unit_price", "amount"))
                if qty is None or unit is None or amount is None:
                    self.flag(at, "数量、单价、行金额缺失或不是有限十进制数")
                    continue
                raw = qty * unit
                calculated[key] = rounded(raw)
                raw_sum += raw
                if calculated[key] != amount:
                    self.flag(at + ".amount", f"行金额应为 {calculated[key]}，底账为 {amount}")
                for field, expected in (("qty", qty), ("unit_price", unit)):
                    locator = row.get(field + "_locator")
                    if locator:
                        self.amount_at(at + "." + field + "_locator", source, locator, expected)
            total = number(q.get("total"))
            if "ceiling" in q:
                self.check_ceiling(q, total)
            if len(calculated) == len(lines):
                expected = sum(calculated.values(), Decimal(0)) if aggregation == "line_then_sum" else rounded(raw_sum)
                if total != expected:
                    self.flag("quote.total", f"按本轮口径合计应为 {expected}，底账为 {q.get('total')}")
            refs = q.get("references", [])
            if not isinstance(refs, list):
                raise InvalidManifest("quote.references 应为数组")
            if not refs:
                self.flag("quote.references", "尚未登记本轮输出中的报价引用位置", "pending")
            for i, ref in enumerate(refs):
                at = f"quote.references[{i}]"
                if not isinstance(ref, dict):
                    raise InvalidManifest(f"{at} 应为对象")
                key = string(ref.get("line_id"))
                expected = calculated.get(key) if key else total
                value = number(ref.get("value"))
                if string(ref.get("round")) != string(q.get("round")):
                    self.flag(at + ".round", "引用轮次与当前报价不同")
                if value is None or value != expected:
                    self.flag(at + ".value", "引用值与本轮行金额或总价不一致")
                self.amount_at(at + ".locator", self.files["outputs"].get(string(ref.get("output_id"))),
                               ref.get("locator"), value)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", type=Path)
    parser.add_argument("--read-evidence", action="store_true", help="回读已用于结论的证明原位并对照摘录或视觉记录")
    args = parser.parse_args()
    try:
        path = args.manifest.resolve()
        with path.open(encoding="utf-8-sig") as fh:
            data = json.load(fh, parse_float=Decimal)
        if not isinstance(data, dict):
            raise InvalidManifest("顶层应为对象")
        audit = Audit(data, path.parent, args.read_evidence)
        audit.files_check()
        audit.requirements_check()
        audit.quote_check()
    except (OSError, ValueError, InvalidOperation, RecursionError) as exc:
        print(json.dumps({"status": "invalid", "error": str(exc)}, ensure_ascii=False))
        return 2
    audit.findings.sort(key=lambda finding: finding["level"] != "blocker")
    print(json.dumps({"status": "review" if audit.findings else "checked",
                      "scope": "只核对已登记的结构化数据和支持的文件位置；正式提交条件需单独复核。",
                      "findings": audit.findings}, ensure_ascii=False, indent=2))
    return 1 if audit.findings else 0


if __name__ == "__main__":
    sys.exit(main())
