# ExpCard Converter · Python Web

![ExpCard Converter：从 Excel 条件表到逻辑分组，再到 Word 说明书](docs/images/hero.svg)

**把 Excel 试验卡，转换成可逐条核对的 Word 逻辑说明书。**

本机读取 `.xlsx` / `.xlsm`，保留逻辑层级和原表坐标，直接生成 Word。浏览器只负责本地交互，工作簿无需上传。

**[下载 Windows x64 便携版](https://github.com/ZJHAO233/expcard-converter/releases/download/v2.1.0-modern/ExpCardConverter-PythonWeb-v2.1.0-modern-windows-x64.zip)** · [版本更新](https://github.com/ZJHAO233/expcard-converter/releases/latest) · [从源码运行](#从源码运行)

## 转换流程

![流程示意：导入 Excel，在预览里按坐标回看原表，导出 Word](docs/images/workflow.svg)

| 导入与识别 | 预览与复核 | Word 导出 |
| --- | --- | --- |
| 选择单张或全部工作表。按表头、合并区域识别章节、条件与分组。 | 在说明书、原表、逻辑树与 Markdown 间切换。点击坐标核对原值，歧义项单独列出。 | 支持智能、内联或分层排版；可导出带目录的正式说明书，或仅导出简洁正文。 |

## 界面实拍：原表对照

![玻璃主题实机截图：中间高亮「出口压力正常」，右侧显示原表条件 B6 和信号 C6](docs/images/source-compare.png)

点击正文中的条件，右侧会高亮对应的 Excel 单元格。图中「出口压力正常」对应条件 **B6** 和信号 **C6**（合成样例）。

## Windows 便携版（推荐）

下载并解压发布包后，双击根目录的 `启动工具.bat`。程序会启动本地服务并自动打开浏览器。

便携包已包含 Python 运行时和依赖库，提供内置通用 Word 样式，不需要另外安装 Python、Node.js、Pandoc 或联网安装依赖。如需使用自有 Word 模板，可将 `.docx` 文件放进工具目录的 `templates/`。

启动后只监听 `127.0.0.1`。关闭启动窗口即可停止服务。

## 从源码运行

需要 Python 3.12+：

```powershell
python -m pip install -r requirements.txt
python app.py
```

Windows 也可以直接双击仓库根目录的 `启动工具.bat`。如果目录中有 `python-runtime/python.exe` 或 `python.exe`，启动脚本会优先使用它。

支持 `.xlsx` 和 `.xlsm`；旧版 `.xls` 请先另存为 `.xlsx`。

## 使用流程

1. 导入 Excel，选择当前工作表或全部工作表；
2. 选择智能、内联或分层排版；
3. 在说明书、原表、逻辑树和 Markdown 视图之间复核；
4. 点击正文中的来源坐标，查看右侧原表对照；
5. 点击“导出 Word”，确认导出范围、待复核项和输出文件名；
6. 正式说明书在 Word 中打开后，右键目录选择“更新域 → 更新整个目录”。

“最近使用”只保存文件名、大小和日期，不保存 Excel 内容。正式工程说明书的项目名称、文档代码、版本、审批信息等，可在“文档设置”中填写，并保存在当前浏览器的本机设置中。

### Excel 逻辑识别

- 有明确表头时，按条件列和合并范围识别分组。`1.相与`、`1.相或` 或标题内明确的 `(与)`、`(或)` 只标记该小节的关系，不改变子分组。
- 定值、取反和时序只在能对应到具体条件或整个分组时写入正文，并保留原单元格坐标。没有标签的 `5s` 原样保留，不自动解释为延时或脉冲。带时序的多条件组，即使选择内联排版，也会分层显示、只写一次组限定。
- 数字定值保留常用的 Excel 百分比、小数、千分位和带引号或转义的单位格式。暂不支持的自定义格式不写进正文；复核清单提供单元格、底层数值和格式。旧式表头只采用能辨认的逻辑列，不从确认栏、备注栏或未知列猜条件。
- 无法匹配的定值、异常编号、无法读取结果的公式，以及有歧义的逻辑，需查看网页待复核项和原表。工具读取 Excel 已保存的公式结果，不执行公式，也不验证缓存是否为最新。

## Word 输出

- **正式工程说明书（推荐）**：封面、版本控制表、目录、页眉页码、总则、工作表层级和待复核附录。
- 正式导出至少需要识别到一条条件。整本部分工作表没有条件时，只将有条件的表写入正文和目录；其余表名会出现在导出确认和 Word 的「原表说明」附录中。
- **简洁工程正文**：不添加封面和目录，适合快速输出正文。
- Excel 直接生成 Word，不经过 Markdown → Word 转换，因此不会引入额外的层级和样式损失。

## 规则与项目配置

- `converter.py`：表格结构、合并区域、章节边界和来源坐标。
- `logic_model.py`：逻辑节点、规则读取和语义分类。
- `document_layout.py`：网页、Markdown 和 Word 共用的排版计划。
- `formal_word.py`：正式工程说明书生成器。
- `word_style.py`：简洁工程正文样式。
- `rules.json`：表头、章节标记、正则、运算词和输出规则。

如需设置本机项目预设，可在当前目录创建不纳入版本控制的 `config.local.json`：

```json
{
  "documentPresets": [
    {
      "name": "示例项目",
      "options": { "projectName": "示例项目" }
    }
  ]
}
```

不要将真实试验卡、导出文档、企业标识或本机项目配置提交到公开仓库。

## API

- `GET /api/health`
- `GET /api/templates`
- `GET /api/config`
- `POST /api/convert`
- `POST /api/convert-workbook`
- `POST /api/convert-workbook-to-word`

旧版 Markdown 转 Word 接口已移除；Word 由 Excel 解析结构直接生成。

## 测试与构建

在仓库目录运行：

```powershell
python -m unittest -v
```

单元测试使用内存样例，不依赖真实工程文件。Windows 便携包应在目标环境实际启动并完成一次 Excel 导入和 Word 导出验证后再交付。

发布包单独上传至 GitHub Releases，不纳入源码 Git 提交。公开包不包含工程专用模板、企业标识、项目数据或个人本机配置。

## 注意事项

本工具负责保留原表文字、层级和来源坐标，不能替代工程人员对控制逻辑的审核。无法确认含义的分组会保留原文并标记为待复核，不会自动猜测实际控制行为。
