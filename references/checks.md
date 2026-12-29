# 响应文件底账与独立质检

以[画像](profile.md)核定的对象、包和阶段为界。证据确实限用于某包或阶段时才在 evidence 条目写 `package`、`stage`，值与本轮同名字段精确对应。人员、版本或标的需要逐项匹配时，在 criterion 和对应证据中分别填写 `person`、`version` 或 `item`，沿用同一原文标识。核对授权书范围、签发主体、原件和有效时间。材料不适用只说明该证据不足，否决条件另查本次原文。

先列可能导致无法参与、无效或无法递交的问题，再列评分损失、证据和一致性风险，最后列一般排版问题。每项注明依据、发生位置、影响、具体修改及待决人。根据本轮范围补做[评审与交叉比对](evaluation.md)和[暗标及电子交付](delivery.md)。机器检查的 blocker 表示需要优先处理的矛盾，具体评审后果由项目条款决定。

## 承诺核对

凡有函件模板，先按[函件原样复制与核对](forms.md#函件原样复制与核对)检查全部固定文字，语义一致仍须核查逐字差异。以下对自拟承诺的删改要求不适用于采购方固定原文。

1. 从原文查成稿。核清谁在何时、满足什么条件时须承诺什么，是否须单独出函、由谁签章。逐项核对指定范本和应承诺事项。要求证明时，未经明示允许不得用承诺代替。不得把后续提供材料写成已经取得，也不得代第三方作保证。
2. 从成稿查原文。对每句新增承诺，在内部底账关联本轮适用条款、页码和原句，核对函件、响应表和方案。删除自行增写的无据义务，尤其是提前履行、缩短时限、扩大免费范围、延长质保、兜底赔偿或放弃权利。只审核或超出局部修改范围时，列出原句、差异和建议，不改已确认内容。

例如，原文仅要求“成交后按采购人书面通知提供样品”，自拟承诺可写“我方承诺，成交后按采购人书面通知提供样品。”不得自行改成“成交后两日内免费提供全部样品”。

## 格式及文件核查

检查技术方案时用[四级标题规则](technical-headings.md)对照招标目录和评分项，检查层级、编号、命名和落点。区分正文四级大纲与默认三级目录，核实下级能否在导航中展开。修改过标题时在副本试插和删除同级标题，核对编号顺延及重新起算。检查跨页和所有受影响的索引、书签、引用与页码。

先对照本轮有效招标文件及补遗核查格式。按适用分册或表单逐项回读明示的规定，例如字号、行距类型、页边距、表头底色及编号。已有段和新增段都要覆盖；原稿或技能默认值与规定冲突处须在交付前纠正。其余属性再与同类原稿比较。

本轮有正文统一或补写时，在保存后重开的 Word 文档中，比较同一章节的修正段和新增段。段落设置里的“固定值 22 磅”“最小值 22 磅”和“多倍行距”有不同的换行效果，要核对类型、单位及数值。在测试副本按回车再写一段，确认继承的是已按招标规定校准的样式。最后核对章节跨页处，更新受影响的目录和评标索引。操作见[正文格式统一与续写](body-text.md)。

每标包、每次报价使用一份 `project.json`。补遗、变更或新一轮报价在新版项目副本核对，保留旧版和已人工修改的稿件。脚本只读文件，通过标准输出报告每项问题的 `level`、`at` 和 `message`。以技能目录为当前目录执行：

```powershell
py -3 -X utf8 scripts/check_package.py "D:/本项目/project.json"
```

Python 3.9 及以上，无外部依赖。退出码 `0` 表示已登记、受支持的机器检查均通过，`1` 表示有 `pending` 待办或 `blocker` 矛盾或缺件，`2` 表示输入结构、文件读取或命令参数有误。脚本不生成“可提交”结论。正式件仍需对照原文检查漏提条款与交付清单，逐页核对模板、签章、图像清晰度、索引和版式，并按项目要求核对客户端及加密环节。

## 最小可运行样例

回读也可直接用清册的 `line[2]`、`word/document.xml/block[3]`、`word/document.xml/block[4]/row[2]`、`参数!B2` 或 `PDF:p2`。Word 块号包含表格，段号仅数段落。回读结果与可见原文不同时，核对修订、合并格、公式、文本框和原件版次。

整包复核使用 `python scripts/check_package.py project.json --read-evidence`。用于确定结论的每项证据填写原件的真实 `excerpt`，并用 `read_locator` 指定可读位置（如 `line:2`、`docx:t1:r2:c2`、`xlsx:参数!B2` 或有文字层 PDF 的 `pdf:p:2`）。证据的普通 locator 仍可写人用的页码。脚本会核对原位是否含摘录及完整型号，编制人员还须复核数值是否属于同一参数列、单位和对象。跨页、图像或无法提取的内容，应看原页后填写 `visual_check` 的 locator、observed 和 source_sha256，沿用前述人工定位并记清所见。脚本只检查这份目视记录和版本，不将其标成机器识图。

在技能目录的 PowerShell 运行以下整段代码。它会在临时目录创建两个小文本文件与底账，核对一条编排要求，返回 `checked`。删掉样例中的 `响应.txt` 再运行最后一行，会报缺件。

```powershell
$bidCheckDemo = Join-Path ([IO.Path]::GetTempPath()) ("bid-check-" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $bidCheckDemo | Out-Null
Set-Content -LiteralPath (Join-Path $bidCheckDemo "采购.txt") -Encoding utf8 -Value "正文须有目录。"
Set-Content -LiteralPath (Join-Path $bidCheckDemo "响应.txt") -Encoding utf8 -Value "目录"
@'
{
  "as_of":"2026-06-30","price_required":false,
  "sources":[{"id":"T","role":"tender","path":"采购.txt"}],
  "outputs":[{"id":"B","role":"response","path":"响应.txt"}],
  "evidence":[],
  "requirements":[{"id":"R1","source_id":"T","locator":"第1行","scope":"applicable",
    "status":"met","basis":"response","response":"已编入目录","destination":"响应.txt 第1行"}]
}
'@ | Set-Content -LiteralPath (Join-Path $bidCheckDemo "project.json") -Encoding utf8
py -3 -X utf8 scripts/check_package.py (Join-Path $bidCheckDemo "project.json")
```

## 一份底账的字段

开启原页回读时，数值条款另查摘录内是否同时出现已登记的数值及相邻单位。原表用列头表达单位或把型号放在上一页时，应联合查看表头、数据行及相邻页，报告这一自动检查的限制；同一行有多个型号时，以实际产品所在列为准。

未参与机检的展示字段允许保留。项目可扩充 `project`、`package`、`source_reviews`，条款可扩充 `category`、`source_text`、`owner`、`next_action` 等，生成内部清单时沿用相同 ID。

| 字段 | 格式及核对口径 |
| --- | --- |
| `as_of` | `YYYY-MM-DD`。根据本项目指定的证据核验日期填写；各条款基准不同的，记录差异并分别复核。有效期起、止日均计入。 |
| `subject`、`model` | 本轮参与方和已选型号。联合体成员、制造商证书、多型号或同包多品目，应逐条填写 `criterion.subject/model`。服务或格式要求可不设型号。 |
| `sources[]` | `{id,role,path}`。采购依据可用 procurement、tender、template、amendment、addendum。按用途区分证据 evidence、核准价 approved_price、评审记录 evaluation_record、参考资料 reference、历史稿 historical 和人工稿 draft。只有确有限定的来源才填 `package`、`stage`、`round`，与底账顶层或报价轮次核对。文件路径相对于底账所在目录，不支持绝对路径和 `..`。扫描来源、证据、模板均保留原件。 |
| `outputs[]` | `{id,role,path}`。可用 response、form、quote；须独立交付的附件逐件用 `role:"attachment"` 并填 `source_id` 指向来源。内部清单用 `role:"internal"`。来源与输出需有独立实体，不得用不同 ID 重报同一文件。 |
| `delivery_dir` | 可选的正式交付专用子目录。提供后比对实际目录树，任一额外文件、放错位置的产物或内部文件混入交付目录均报告。有单列要求的表格须在规划阶段逐一登记，脚本无法凭空发现清单和磁盘同时漏列的表格。 |
| `evidence[]` | `{id,source_id,locator,subject}`，另按需加 `model,metric,value,unit,valid_from,valid_until`。用真实来源实体，位置可写页/节/表格。未设日期代表未声明，不作永久有效推断。 |
| `requirements[]` | 每行有 `id,source_id,locator,scope,status`。适用范围 `applicable/unknown/not_applicable`。未决范围用 `pending/missing/conflict`；不适用必须填 `status:"not_applicable"` 与 `scope_reason`。 |
| `requirements[].status` | 有效范围内使用 `met/negative/missing/conflict/pending`。证实低于要求填 negative；仅无材料填 missing；两个可用的真实来源相矛盾填 conflict 并给出原件位置。重大未满足项用 `criticality:"mandatory"`，确定负偏离会记 blocker；普通未决事项记 pending，均进入复核。分级用于处理缺口，标包否决结论须对照原文。 |
| `requirements[].basis` | 默认为 evidence。事实结论 met/negative 填 `evidence_ids`；编排、目录、纯方案计划等无须证明的内容可填 response，并在 met 时填写 `response` 和 `destination`。须签章而尚未办理可登记为 pending。资格、参数或未经确认的商务承诺不能靠改变 basis 转为已满足。 |
| `requirements[].criterion` | 例如 `{"subject":"制造商乙","model":"X24","metric":"千兆电口数","op":">=","value":"48","unit":"口"}`。运算符限 `>= > <= < =`；至少写比较符、值、单位。遇同单位不同指标同时在材料中填同一 metric。服务数值可以没有型号；参数依赖报价选型而当前型号未定时增加 `model_required:true`。任一有效材料的数值相互矛盾即提出复核。数值字串支持十进制，保持单位完全相同；等效替代、量纲转换或范围条件需先核原件并留依据。 |
| `requirements[].validity_required` | 设为 true 时，证明材料须有可核的 `valid_until`。若原件明确长期有效，可单独复核并说明；不要为了通过检查编造止日。 |
| `price_required`、`quote` | 本轮是否要求报价填 true/false，未知或未填则 pending。应报价但价格未确认可暂缺 quote，并继续生成其他草稿。 |
| `quote.ceiling` | 仅在本轮有明确总价上限且币种、金额单位、含税范围与报价一致时填写，如 `{"source_id":"T","locator":"xlsx:控制表!C2","currency":"CNY","op":"<=","value":3300}`。按原文区分 `<` 与 `<=`，定位到能独立读出金额的原位。预算单独记录，分项、费率与阶梯限价按原文另核。 |

来源、产物、证据和条款四个数组必须出现，尚无材料时相应数组可为空。各数组内 ID 独立且唯一。多个有效证明中数值冲突，或已知原件与历史文字不符，先填冲突或待办，人工核清材料版本及适用对象后再登记该项用于结论的证据。证明页码、原文含义和电子签章状态需人工核验；脚本对参数核对的是底账抄录值及其关联的实际文件，不能替代阅读原件。未列入条款的证据不会自动被发现。

## 报价及引用

证照按条款的适用时点核对。仅当某条明确另有核验日时使用 `criterion.as_of` 指定，其他条款沿用本轮 `as_of`。尚未发生且日期未确定的事件保留待核。

以下对象是 `quote` 的一个完整示例，`P1` 应为登记的本轮报价依据（可写 `round:"初次"`），`O1`、`O2` 是实际输出。币种、税费口径、精度和舍入规则要取自本轮项目文件或已确认报价，不能自行采用示例值。

```json
{
  "round":"初次","currency":"CNY","source_id":"P1",
  "scale":2,"rounding":"half_up","aggregation":"line_then_sum",
  "lines":[{"id":"L1","qty":"3","unit_price":"1.005","amount":"3.02",
            "qty_locator":"xlsx:明细!B2","unit_price_locator":"xlsx:明细!C2"}],
  "total":"3.02",
  "references":[
    {"output_id":"O1","locator":"xlsx:报价表!D2","round":"初次","line_id":"L1","value":"3.02"},
    {"output_id":"O2","locator":"docx:t1:r2:c3","round":"初次","value":"3.02"}
  ]
}
```

- `scale` 是 0–8 的整数。`half_up` 为四舍五入，`half_even` 为五舍到偶数，`down` 向零截断。每行核对数量乘单价后按给定位数舍入的行金额。总价采用 `line_then_sum` 时合计已舍入行金额，采用 `sum_then_round` 时合计未舍入行金额后统一舍入。数量、单价、行额、合计空值都不能自动当零。币种按清单中的单一币种处理。
- 每个需引用报价的位置应逐一列出。提供 `line_id` 时对该行金额，否则对本轮总价。脚本既核对底账中的引用值、轮次，也打开实际输出读取该字段。`qty_locator/unit_price_locator` 可回读报价依据里的原始单价和数量；缺少这两项时仅按已抄录数字核算，应人工核源。
- 文本行 `line:2` 从 1 起，要求 UTF-8；Word 正文顶层段落 `docx:p:3`、第 1 个正文顶层表格第 2 行第 3 个物理单元格 `docx:t1:r2:c3`；Excel 直接单元格 `xlsx:报价表!D2`。仅自动判断定位位置为单一数值的字段，支持千分位及常见货币标记。合并表格、金额大写、公式单元格、PDF、截图、嵌套表格以及外部客户端字段等需人工回读。
- 不同税率、阶梯费率、可选项、折扣、评审价、首次申报与最终报价、复杂舍入口径分别取得项目依据。先按实际口径拆明细并核准可以同表相加的对象；超出这两个汇总公式时，保留 pending 和原计算表供人工重算，避免对不兼容的规则强行套算。脚本不检测抄录时遗漏的报价行或从未登记的引用，不进行税率推定或自动报价。
