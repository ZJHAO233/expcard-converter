# ExpCard Converter · Python + Web

这是 Python 后端 + 本地 Web 界面的版本：Excel 解析、逻辑转换和 Word 生成在 Python 中完成，浏览器只负责显示和操作。Word 由 `python-docx` 直接从 Excel 解析后的结构写入，不再走 Markdown→Word，因此不会承受 Markdown 转换造成的样式和层级损失。Markdown 仅保留为预览/调试结果。启动后只监听 `127.0.0.1`，不会把文件上传到网络。

## 直接运行

在本目录使用 Python 3.12+（建议在虚拟环境中运行）：

```sh
python -m pip install -r requirements.txt
python app.py
```

工具会打开本机浏览器，地址以控制台显示为准，关闭控制台即停止服务。Windows 也可以双击 `启动工具.bat`；如果目录内有配套的 `python-runtime/`，启动脚本会优先使用其中的 Python。

支持 `.xlsx` 和 `.xlsm`；旧 `.xls` 请先另存为 `.xlsx`。左侧拖放导入、工作表列表、当前/全部转换和下载操作；中间可切换原表、逻辑树、说明书、Markdown，右侧可点击大纲。支持浅色、深色、玻璃主题，以及选择本地 Word 模板。整个前端不使用外部 CDN。

## 合并区域解析与待复核项

同一「试验内容」内，如果后续自动停、保护停等小节未重复填写表头，继承本试验内容最近一次有效表头的条件列范围；遇到新设备、新试验内容或试验恢复等边界即清除继承。支持一百及以上的中文编号设备标题。

有「信号名称」表头时，若能根据同行条件和合并关系确定该信号只对应一个具体条件，按「条件描述（信号名称）」输出，不另起编号。已有完整同一编码时不再追加；只有信号名称，或无法明确对应时，保留原来的条件输出。网页预览和逻辑树可分别跳转到条件和信号名称的原表位置。

工作簿转换以「试验内容」中的表头确定条件列范围，按 Excel 纵向合并区域递归组合条件；支持相与、相或、多层分组及带脉冲/延时文字的运算符，不将定值、确认、备注当作条件。空条件行直接跳过；同名章节逐个保留，不合并、不提示。已确认的 `R优先` 分组保持源名称及分层结构，不再提示；这不代表推断其运行行为。其他无法确认含义的分组仍保留原文及提示，点击预览底部的「待复核」查看源坐标。Markdown 和 Word 使用同一个解析结构。此工具仅转换原表文字及层级，不能代替工程人员对控制逻辑的审核。

## 2.0 逻辑模型及复核工作台

- `converter.py`：表格结构识别、合并范围、来源坐标与章节边界。
- `logic_model.py`：统一逻辑节点、规则读取与语义分类。与、或、限定逻辑、命名组、特殊项、未知项分别标识，不把未知分组自动解释为布尔关系。
- `rules.json`：可维护的表头、章节标记、正则、运算词及输出规则。保存后重新转换即可加载；若改变默认排版，重新打开网页可同步默认下拉值。修改规则前请备份，并用典型试验卡验证。规则格式不正确时应修正报错，不要绕过。
- `document_layout.py`：同一排版计划供网页、Markdown 和 Word 使用；Word 以实际段落缩进直接生成。
- `word_style.py`：内置「简洁工程正文」样式。A4 纵向、黑体分级标题、宋体 12pt 正文、悬挂编号与对齐换行、逻辑分组加粗、待复核文字提示、页眉及自动页码。选择本地 DOCX 模板时仍沿用旧模板样式。
- `formal_word.py`：默认「正式工程说明书（推荐）」，包含三栏页眉、封面、版本控制表、两级目录、Word 原生多级列表、总则及按需生成的原表说明附录。每个工作表设一级标题，设备和逻辑类别分别使用二级、三级标题。项目、单位、文件编号、版本及审批信息通过「文档设置」填写并保存在当前浏览器中。初始版本为“样稿”，请在人工复核、审批后再发布。

导出正式说明书后，在 Word 打开并更新目录（右键目录→更新域→更新整个目录，或 Ctrl+A、F9）。目录条目自带跳转链接；生成器不依赖 Word/Pandoc 排版引擎，因此首次生成时页码为待更新域而非猜测值。Word 更新后保存即可。简洁正文导出不添加封面、目录或复核附录。修改项目名称或文档标题不会修改源 Excel，实际输出文件名仍由文件名输入框控制。

### 封面与总则设置

封面使用两行二号黑体标题、三行签批栏及底部编制单位和日期。页眉名称留空时沿用封面字段；修订日期和人员独立填写。多行概述、编制依据和硬件配置按独立段落排版，首行缩进两字符。

公开源码不附带项目预设或企业标识。可在当前目录创建不纳入版本控制的 `config.local.json`，通过 `documentPresets` 添加本机预设，例如 `{"documentPresets":[{"name":"示例项目","options":{"projectName":"示例项目"}}]}`。如有使用权限，可把标识放在 `assets/engineering-logo.png`，不提供则导出通用文字页眉；本地 Word 模板放在 `templates/`。不要提交真实试验卡、导出文档或项目资料。

使用步骤：导入 Excel → 选择当前或全部工作表 → 选择智能/内联/分层排版 → 复核 → 导出 Word。原表视图保留值和合并区域（不是 Excel 格式的像素级复刻），每页 60 行，可输入坐标跳转；逻辑树可展开/折叠、筛选待复核项，点击带坐标的节点定位原表。全部转换时，切换单张复核工作表不会改变全文导出范围。

智能排版默认在深度不超过 2、长度不超过 72 字符时使用行内表达；复杂逻辑使用分层。内联模式优先保留行内表达，分层模式展开全部组；无法确认含义的分组仍优先分层，保留原文与复核标记。限定词保留原始作用层级，不猜测实际控制功能。

规则文件常用字段：`table.header`、`table.conditionColumn`、`table.stopColumns`、`table.contentSection`、`table.skipSections`、`table.titlePatterns`、`aliases`、`qualified`、`specialR`、`confirmedSpecialR`、`namedGroups`、`output.mode`、`output.max_inline_depth`、`output.max_inline_length`。`confirmedSpecialR` 是已确认采用原结构输出的特殊 R 分组完整名称列表，不是正则；其他特殊 R 名称仍提示。别名只可映射到「且」「或」「或取反」；后者保留待确认。正则规则使用 Python 正则语法。

## API

- `GET /api/health`
- `GET /api/templates`：列出可选的本地 Word 模板
- `POST /api/convert`：`{rows, sheetName}`
- `GET /api/config`：应用配置及默认排版模式
- `POST /api/convert-workbook`：`{workbookBase64, sheetName, allSheets, layoutMode?}`；返回每张表的原始值、合并区域、逻辑节点、排版行与待复核项
- `POST /api/convert-workbook-to-word`：`{workbookBase64, sheetName, allSheets, filename, sourceFilename?, template?, layoutMode?, documentOptions?}`；Excel 直接生成 Word。`template="__formal__"`（或省略）为正式说明书，`template=""` 为简洁正文，其他值为本地模板文件名。`documentOptions` 包含 `projectName, documentTitle, headerTitle, headerProject, documentCode, version, organization, author, reviewer, approver, date, revisionDate, revisionAuthor, overview, basis, hardware, revisionNote`，均为字符串。
- 旧 Markdown 转 Word 接口已移除；不能用 Markdown 生成 Word。

## 测试与便携交付

在本目录运行 `python -m unittest -v`。单元测试使用内存样例，不依赖项目文件。

工具不依赖 Node.js、Pandoc 或外部 CDN。Windows 便携包应包含带依赖的可分发 Python 运行时；分发前在目标环境测试启动及导出。运行时和便携 ZIP 不纳入源码提交。

## 重要说明

Python 版现在提供可独立运行的解析器和 Web 服务。由于原仓库最新版的 `convert.js` 包含复杂的历史规则，正式替换 Node 基准前，建议继续用真实 Excel 建立黄金结果对照；当前 Node 版目录仍保留作为结果基准。
