# 一份底账驱动核查和内部工作表

首次建档按[项目画像](profile.md)填写 `profile` 与 `subject_label`。已有底账可继续使用。登记画像时工作簿增加“项目画像”页。“资料索引”按已登记内容增列标包、阶段、轮次、标的、人员及版本。按阶段将[评审和一致性](evaluation.md)及[分册检查](delivery.md)报告通过更多 `--report` 参数并入同一工作簿。先处理影响参与资格、强制条件、报价及递交的问题。

交付前把同一版本的两份检查结果转成 UTF-8 JSON 文件，再运行 `python scripts/workpapers.py project.json 内部/本轮核对表.xlsx --report 内部/来源核查.json --report 内部/交付核查.json`。条款补件在“待办”页，机检发现的漏件、错位及金额差异在“核查问题”页，首页可见两类信息的数量。

为每个标包和响应轮次建一个 project.json，放在本轮项目根目录，清单内所有路径相对它。可采用“原件/、内部/、拟交/”等结构。原始文件若在授权的其他目录，作为本轮不可修改的输入副本引入，并记录原路径和散列。输入目录与输出目录分开。文件移动后保留条款编号；以原始路径、散列及位置核对新旧对应关系。

## 建立可双向追查的记录

| 数据 | 记什么 |
| --- | --- |
| sources | 每份实际输入的 id、path、role，以及比对过的 sha256。read_sources.py 的 source_id 可直接用作 id。缺失但被引用的附件也登记并列入待办。 |
| source_reviews | 按读取清册逐个记录 source_id、locator、state、requirement_ids、reason。state 使用 mapped（有条款）、background（背景）、not_applicable（不适用）、pending（待核），后三类写明原因。范围合并用 locators 数组明确列出实际单元。抽取警示另在 inspection 写原件核读方式及结论。 |
| requirements | 使用稳定 id、category、source_text、source_id、locator、scope、status、response、destination、evidence_ids。必要时附 flags、score、owner、next_action。destination 写实际章节、表格行、附件或办理动作。属于自愿可得分条件时保留分档与证明要求。多处来源另记 additional_sources 及其位置。 |
| evidence | 对每个证据编号记录来源、定位、原页读到的适用主体/型号、实际值与单位，相关时再记有效期；excerpt 保存具体字段或精简摘录。资料复用先核本项目范围。 |
| outputs | 按项目要求从已确认的交付清单生成，包括目前尚缺的独立材料。填 id、path、role；来自原件的独立附件关联 source_id。纸质密封、到场演示、CA签章等是办理事项，各自登记在条款与待办。 |
| quote | 价税口径、舍入顺序、轮次和授权来源来自本包依据。脚本可核简单十进制数量乘单价及合计；费率、折扣、多币种及专用清单按原文件规则独立验算，并记录实核范围。 |

当条款同时要求参数、报告和盖章时分别登记动作，引用同一原文。企业事实用 evidence；已实际执行、可以在成稿检查的版式或行动用 response。未来待签的事项继续标待办。状态及校验字段约定见 [交付核查](checks.md)。

下方是工作表与交付核查的最小示例。运行来源覆盖检查时，从读取清册复制本次 sha256 到 sources 的对应记录。条款的 locator 默认使用清册给出的精确位置。复杂条款可用 source_locs 数组记录同一来源的多个原位，并将人可读页码放在 locator。跨文件补充依据可放入 additional_sources 数组，其中每项包含 source_id 及 locator 或 source_locs。报价工具回读金额的位置语法另见 checks.md。

假设“原件/采购要求.txt”第一行要求提交服务方案，本轮明示无需报价，“拟交/服务方案.docx”是已生成的草稿。运行时替换示例中的项目数据。

```json
{
  "project": "服务采购",
  "package": "第1包",
  "stage": "首次响应",
  "subject": "示例服务公司",
  "as_of": "2026-12-18",
  "price_required": false,
  "delivery_dir": "拟交",
  "review_limits": "本轮依据采购要求第一行，需在正式交付前查看排版校样。",
  "sources": [{"id":"S1","path":"原件/采购要求.txt","role":"tender"}],
  "outputs": [{"id":"O1","path":"拟交/服务方案.docx","role":"response"}],
  "requirements": [
    {"id":"R001","category":"文件组成与签署","source_id":"S1","locator":"line[1]",
     "source_text":"提交服务方案。","scope":"applicable","basis":"response","status":"met",
     "response":"已编入服务方案。","destination":"服务方案.docx · 服务实施","evidence_ids":[]}
  ],
  "source_reviews":[{"source_id":"S1","locator":"line[1]","state":"mapped","requirement_ids":["R001"]}],
  "evidence":[]
}
```

运行 `python scripts/workpapers.py project.json 内部/本轮核对表.xlsx`。同一份 JSON 交给 `python scripts/check_package.py project.json` 检查。表格首页给出核查范围和条款待办数，筛选“待办”可按责任方处理；“逐条响应”供原文和成稿互查。遇到缺重要字段或已存在的输出，修正数据或生成新版本。

对包含完整来源清册的项目，还要执行 `python scripts/coverage.py 来源清册.json project.json`。脚本按原始来源编号或已核散列匹配来源，列出未登记、待核、指向未知条款、变更及缺少阅读结论的来源单元。如果采购原文既有整页文字也有表格块，两者均可映射至同一批条款，表格脚注仍需单独回看。资料库、历史样稿和企业证据用相应 role 区分；作为采购依据的正文、格式、补遗及采购清单统一用 tender、template、amendment 或 procurement。此核对仅证明归档链条存在。原文阅读、语义完整和证据真伪应单独说明。

