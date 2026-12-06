# 中文投标响应文件编制

把招标文件、补遗和已有的投标资料交给 `bid-response-zh`，它会按采购方指定的目录和原表编制可编辑的 Word 响应稿，并用 Excel 列出逐条响应、证明材料和待补事项。适用于中文招标、磋商、询价和比选项目，也可以单独用来拆标、搭框架或复核已有文件。

[从 GitHub 下载技能包](https://raw.githubusercontent.com/shihaoxuanya/bid-response-zh/main/bid-response-zh.zip) · [从 Gitee 下载技能包](https://gitee.com/rhoxy/bid-response-zh/raw/main/bid-response-zh.zip)

## 用它编标

| 环节 | 能帮你做什么 |
| --- | --- |
| 读招标文件 | 逐项梳理资格、技术、商务、报价和评分要求，标出原文位置。签章、正副本份数、封套标记、电子加密和递交时间也列入核查。 |
| 编响应文件 | 沿用采购方规定的分册顺序、表头和签署位置。在响应表里把条款、响应内容和证明页对应起来，方便评审和内部复核。 |
| 写技术方案 | 把评分点展开为现场能执行的步骤，注明谁操作、何时交接、出现例外怎样处理，以及验收时查哪份记录。有类似标书时，挑出适用的做法与配图，按本次条件改写或重绘。 |
| 在 Word 里继续改 | 自拟章节采用原生多级标题，插入同级标题后，后续编号会顺延，目录可以刷新。已有稿可以只转换选定技术章节的手打编号。 |
| 统一正文并续写 | 从原稿选一段排版正确的正文，统一同类段落的字体、字号、行距、段落间距和缩进。补写时沿用同一段落样式，回车后能接着写。[正文排版说明](references/body-text.md) |
| 查缺件、接着改 | 把缺少的证明、待确认的报价和承诺列成清单。收到补遗、补证或改价后，定位受影响的条款、表格和章节，接着上一版更新。 |

招标文件及有效补遗对格式有规定时，按规定执行。比如仅规定技术标正文须用宋体、1.5 倍行距，就在该册采用这两项设置，其余沿用同类原稿。新增段落也遵循同一规则。

## 安装

| 工具 | 安装方式 |
| --- | --- |
| Codex | 解压技能包，把整个 `bid-response-zh` 文件夹放入用户目录下的 `.agents/skills/`，以后各项目都可以调用。[技能说明](https://learn.chatgpt.com/docs/build-skills) |
| WorkBuddy 桌面端 | 依次打开「专家·技能·连接器」→「技能」→「添加技能」→「上传技能」，选择下载的 ZIP，导入后启用。[技能说明](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Skills-Market) |
| DeepSeek Harness | 解压技能包，把整个 `bid-response-zh` 文件夹放入用户目录下的 `.dsh/skills/`。[技能目录说明](https://github.com/deepseek-ai/deepseek-harness/blob/master/packages/skill/skill-filesystem/README.zh.md) |

要生成 Word 和 Excel，运行环境需能读写项目文件、执行 Python，并提供 `python-docx`、`openpyxl` 和 `lxml`。

## 第一次使用

附上招标文件和已有资料，或指定工具能访问的项目文件夹，然后把下面这段话发给助手。

> 请用 bid-response-zh 编制本项目的投标响应文件。按招标文件规定的目录和表格出一份 Word 审阅稿。另用 Excel 列出每项要求的原文位置、证明材料和待补事项，报价待我确认。

如果手头只有招标文件，可以先说「先拆标，给我响应目录和需要向同事收集的资料清单」。完整流程见[技能使用说明](SKILL.md)，授权条款见 [MIT 许可证](LICENSE)。

已有类似投标方案时，可以这样交代使用范围。

> 请按本次评分项补写技术方案。从参考标书里选出能用的工序和图片，把核验、异常处置和验收写到可执行。把适用的图放在解释它的段落旁，标明需要补证的地方。技术章节使用可自动顺延的多级标题，并更新目录。
