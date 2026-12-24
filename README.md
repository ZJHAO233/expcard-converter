# ExpCard Converter · Python Web

Excel 试验卡 / 逻辑说明书转换工具。它在本机读取 `.xlsx` / `.xlsm`，识别表格结构与逻辑层级，并直接生成 Word 说明书；浏览器只负责本地界面交互，文件不会上传到网络。

> 当前推荐分支：`python-web-modern`

## 功能概览

- Excel 解析、合并单元格识别、试验内容与设备章节识别
- 与、或、限定逻辑、命名组、特殊项和未知项的结构化逻辑模型
- 说明书预览、Markdown 预览、完整原表和逻辑树复核
- 原表坐标定位、条件/信号来源对照、待复核项清单
- 当前工作表或全部工作表转换
- 智能排版、内联排版、分层排版
- Word 直接生成：正式工程说明书或简洁工程正文
- 浅色、深色、玻璃主题；最近使用文件提示只保存文件名、大小和日期
- 导出前确认范围、待复核项、排版模式和输出文件名
- 底部工作流提示：导入 Excel → 识别结构 → 复核逻辑 → 导出 Word

## Windows 便携版（推荐）

下载并解压发布包后，双击根目录的 `启动工具.bat`。程序会启动本地服务并自动打开浏览器。

便携包已包含 Python 运行时、依赖库和 Word 模板，不需要另外安装 Python、Node.js、Pandoc 或联网安装依赖。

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

## Word 输出

- **正式工程说明书（推荐）**：封面、版本控制表、目录、页眉页码、总则、工作表层级和待复核附录。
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

发布包不纳入源码 Git 提交；发布包应包含带依赖的 `python-runtime/`、`templates/`、`assets/`、源码页面和 `启动工具.bat`。

## 注意事项

本工具负责保留原表文字、层级和来源坐标，不能替代工程人员对控制逻辑的审核。无法确认含义的分组会保留原文并标记为待复核，不会自动猜测实际控制行为。
