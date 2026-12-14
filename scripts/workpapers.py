"""Make the internal review workbook from the same project ledger as check_package."""
import argparse
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from new_output import display_text, publish


STATUSES = {"met":"有据响应", "negative":"负偏离", "missing":"缺件", "conflict":"有冲突", "pending":"待确认", "not_applicable":"不适用"}
SCOPES = {"applicable":"适用", "unknown":"适用范围待核", "not_applicable":"不适用"}
TABLE_EDGE = Side(style="thin", color="FF000000")
TABLE_BORDER = Border(left=TABLE_EDGE, right=TABLE_EDGE, top=TABLE_EDGE, bottom=TABLE_EDGE)


def display(value):
    if value is None:
        return ""
    if isinstance(value, list):
        return "、".join(display(x) for x in value)
    if isinstance(value, dict):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def add_sheet(book, title, columns, records):
    sheet = book.create_sheet(title)
    sheet.freeze_panes = "B2"
    sheet.sheet_view.showGridLines = False
    for col, (label, width) in enumerate(columns, 1):
        c = sheet.cell(1, col, label)
        c.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="275361")
        c.border = TABLE_BORDER
        c.alignment = Alignment(vertical="center")
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.row_dimensions[1].height = 28
    for row_id, values in enumerate(records, 2):
        for col_id, value in enumerate(values, 1):
            c = sheet.cell(row_id, col_id)
            original = display(value)
            if len(original) > 32767:
                raise ValueError(f"{title} 第 {row_id} 行第 {col_id} 列超出 Excel 单格上限，请分行保留全文、父条款号及原文定位")
            # A path may contain a real ideographic space. Keep its locator exact.
            c.value = original if columns[col_id - 1][0] == "相对路径" else display_text(original)
            c.data_type = "s"
            c.border = TABLE_BORDER
            c.font = Font(name="微软雅黑", size=10, color="23353B")
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if row_id % 2 == 0:
                c.fill = PatternFill("solid", fgColor="F0F5F5")
    sheet.auto_filter.ref = sheet.dimensions
    return sheet


def projections(items, keys):
    return ([row.get(key) for key in keys.split()] for row in items)


def workbook(data, reports=()):
    if not isinstance(data, dict):
        raise ValueError("需要一个项目 JSON 对象")
    for key in ("requirements","sources","evidence","outputs","source_reviews"):
        if key not in data and key in ("source_reviews","evidence","outputs"):
            continue
        if not isinstance(data.get(key), list) or any(not isinstance(x, dict) for x in data[key]):
            raise ValueError(f"{key} 应为对象列表")
    reqs = data["requirements"]
    evidence = data.get("evidence", [])
    outputs = data.get("outputs", [])
    reviews = data.get("source_reviews", [])
    tasks = [r for r in reqs if r.get("status") not in ("met", "not_applicable") or r.get("scope") == "unknown" or r.get("next_action") or (r.get("status") == "not_applicable" and not r.get("scope_reason"))]
    b=Workbook()
    b.remove(b.active)
    add_sheet(b,"本轮摘要",[("事项",25),("情况",78)],[
        ("项目",data.get("project")),("标包",data.get("package")),("轮次",data.get("stage")),(data.get("subject_label") or "参与方",data.get("subject")),
        ("条款 / 条款待办",f"{len(reqs)} 条 / {len(tasks)} 条"),("来源记录 / 证据记录",f"{len(data['sources'])} 份 / {len(evidence)} 项"),("拟交文件",len(outputs)),
        ("核查范围",data.get("review_limits") or "核查范围待记录。此工作簿用于内部审阅。"),
        ("已导入核查报告",len(reports)),("报告列出的问题",sum(len(x[1]) for x in reports) if reports else "请另查本轮核查结果"),
        ("阅读顺序","先看待办及已导入的核查问题，再按编号找逐条响应、资料及拟交位置。")])
    if data.get("profile"):
        profile = data["profile"]
        if not isinstance(profile, list) or any(not isinstance(fact, dict) for fact in profile):
            raise ValueError("profile 须为项目画像记录数组")
        add_sheet(b,"项目画像",[("识别项",23),("本轮结论或待核内容",54),("依据及位置",42),("适用范围",30)],
                  projections(profile,"field value basis scope"))
    add_sheet(b,"待办",[("条款编号",14),("原因及状态",18),("待补或需确认",57),("责任方",21),("影响位置",33),("依据位置",30)],
              ([r.get("id"),STATUSES.get(r.get("status"),r.get("status") or "待核"),r.get("next_action") or r.get("source_text"),r.get("owner"),r.get("destination"),r.get("locator")] for r in tasks))
    add_sheet(b,"逐条响应",[("编号",13),("类别",23),("条款原文",55),("来源",18),("原文位置",28),("标签",22),("适用性",18),("不适用理由",28),("响应",55),("状态",16),("证据编号",20),("成稿或办理位置",34),("评分/分档条件",35)],
              ([r.get("id"),r.get("category"),r.get("source_text"),r.get("source_id"),r.get("locator"),r.get("flags"),SCOPES.get(r.get("scope"),r.get("scope")),r.get("scope_reason"),r.get("response"),STATUSES.get(r.get("status"),r.get("status")),r.get("evidence_ids"),r.get("destination"),r.get("score")] for r in reqs))
    add_sheet(b,"来源核阅",[("来源编号",15),("原文单元",29),("核阅状态",19),("对应条款",27),("去向或原因",53),("原位复核",45)],([r.get("source_id"),r.get("locators") or r.get("locator"),r.get("state"),r.get("requirement_ids"),r.get("reason"),r.get("inspection")] for r in reviews))
    details = [("package","标包"),("stage","阶段"),("round","轮次"),("item","标的"),("person","人员"),("version","版本")]
    fields = [(key, label) for key, label in details if any(e.get(key) for e in evidence)]
    columns = [("证据编号",15),("来源",15),("证明位置",23),("主体",25),("型号",19)]
    columns += [(label, 18) for _, label in fields]
    columns += [("指标",20),("实际值",15),("单位",12),("适用至",17),("原页支持内容",50)]
    keys = "id source_id locator subject model " + " ".join(k for k, _ in fields) + " metric value unit valid_until excerpt"
    add_sheet(b,"资料索引",columns,projections(evidence,keys))
    add_sheet(b,"交付清单",[("编号",15),("相对路径",58),("类型",22),("取自来源",19)],projections(outputs,"id path role source_id"))
    add_sheet(b,"来源清单",[("编号",15),("相对路径",63),("用途",22),("版本摘要",40)],projections(data["sources"],"id path role sha256"))
    if reports:
        add_sheet(b,"核查问题",[("报告",27),("来源或检查项",40),("原文位置",28),("级别",16),("需要处理的事项",75)],
                  ([label,f.get("at") or f.get("source"),f.get("locator"),{"pending":"待核","blocker":"须处理"}.get(f.get("level"),"需核查"),f.get("message")] for label,items in reports for f in items))
    return b


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("project",type=Path)
    parser.add_argument("output",type=Path)
    parser.add_argument("--report",type=Path,action="append",default=[],help="本轮 coverage 或 check_package 的 JSON 输出，可重复")
    args=parser.parse_args()
    try:
        data=json.loads(args.project.read_text(encoding="utf-8-sig"))
        reports=[]
        for path in args.report:
            report=json.loads(path.read_text(encoding="utf-8-sig"))
            findings=report.get("findings") if isinstance(report,dict) else None
            if not isinstance(findings,list) or any(not isinstance(f,dict) or not isinstance(f.get("message"),str) for f in findings):
                raise ValueError(f"{path.name} 没有可读的核查结果")
            reports.append((path.name,findings))
        publish(args.output, ".xlsx", workbook(data,reports).save)
    except (ValueError,OSError) as exc:
        parser.exit(2,str(exc)+"\n")


if __name__=="__main__":
    main()

