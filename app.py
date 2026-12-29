"""Offline Python web application for ExpCard Converter.

The server deliberately uses only Python's standard library for HTTP serving.
openpyxl and python-docx are bundled beside the portable interpreter, so the
delivered folder can run without internet, Node.js, or a system Python install.
"""
from __future__ import annotations

import base64
import errno
import json
import mimetypes
import os
import threading
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from urllib.parse import quote, urlparse

from converter import convert_rows, convert_workbook_to_docx, read_workbook
from logic_model import Rules

ROOT = Path(__file__).resolve().parent


def load_config() -> dict:
    """Read public defaults and an optional, untracked project configuration."""
    config = json.loads((ROOT / "config.json").read_text(encoding="utf-8-sig"))
    local = ROOT / "config.local.json"
    if local.is_file():
        override = json.loads(local.read_text(encoding="utf-8-sig"))
        if not isinstance(override, dict):
            raise ValueError("config.local.json 必须是 JSON 对象")
        config.update(override)
    return config


def configured_port() -> int:
    try:
        config = load_config()
        return int(os.environ.get("PORT", config.get("port", 3210)))
    except Exception:
        return int(os.environ.get("PORT", "3210"))


PORT = configured_port()
MAX_BODY = 50 * 1024 * 1024
FORMAL_TEMPLATE = "__formal__"
DOCUMENT_FIELDS = {
    **dict.fromkeys(("projectName", "documentTitle", "documentCode", "organization", "headerTitle", "headerProject"), 240),
    **dict.fromkeys(("version", "date", "author", "reviewer", "approver", "revisionDate", "revisionAuthor"), 80),
    **dict.fromkeys(("overview", "basis", "hardware", "revisionNote"), 8000),
}


def validate_document_options(value):
    if value is None:
        return {}
    if not isinstance(value, dict):
        raise ValueError("documentOptions 必须是对象")
    result = {}
    for key, limit in DOCUMENT_FIELDS.items():
        if key not in value:
            continue
        text = value[key]
        if not isinstance(text, str) or len(text) > limit:
            raise ValueError(f"文档设置 {key} 必须为不超过 {limit} 字符的文本")
        if any((ord(c) < 32 and c not in "\t\n\r") or 0xD800 <= ord(c) <= 0xDFFF or ord(c) in (0xFFFE, 0xFFFF) for c in text):
            raise ValueError(f"文档设置 {key} 包含无效字符")
        result[key] = text.strip()
    return result


def safe_name(value: str, fallback: str = "试验卡") -> str:
    value = Path(str(value or fallback)).name
    value = "".join("_" if c in '\\/:*?"<>|\r\n' else c for c in value).strip()
    return value or fallback


def json_bytes(value) -> bytes:
    return json.dumps(value, ensure_ascii=False).encode("utf-8")


def convert_selected_sheets(data: bytes, sheet_name, all_sheets: bool, layout_mode):
    names, rows = read_workbook(BytesIO(data))
    selected = sheet_name or (names[0] if names else None)
    if selected not in names:
        raise ValueError(f"找不到工作表：{selected}")
    targets = names if all_sheets else [selected]
    rules = Rules.load()
    results = [convert_rows(rows[name], name, rules=rules, layout_mode=layout_mode) for name in targets]
    empty_sheets = [result["sheetName"] for result in results
                    if not any(line["kind"] == "item" for line in result["layout"])]
    return selected, names, results, empty_sheets


class Handler(BaseHTTPRequestHandler):
    server_version = "ExpCardPython/2.0"

    def log_message(self, fmt, *args):
        print("[web] " + (fmt % args))

    def send_json(self, value, status=HTTPStatus.OK):
        payload = json_bytes(value)
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

    def send_bytes(self, payload: bytes, content_type: str, filename: str | None = None):
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(payload)))
        if filename:
            self.send_header("Content-Disposition", f"attachment; filename=\"download.docx\"; filename*=UTF-8''{quote(filename)}")
        self.end_headers()
        self.wfile.write(payload)

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/api/health":
            self.send_json({"ok": True, "port": self.server.server_port, "engine": "python", "wordEngine": "python-docx-direct"})
            return
        if path in ("/", "/index.html"):
            self.send_file(ROOT / "index.html", "text/html; charset=utf-8")
            return
        if path == "/api/templates":
            self.send_json(sorted(p.name for p in (ROOT / "templates").glob("*.docx") if p.is_file() and not p.name.startswith("~$")))
            return
        if path == "/api/config":
            try:
                config = load_config()
                self.send_json({"defaultTemplate": config.get("defaultTemplate", FORMAL_TEMPLATE),
                                "documentPresets": config.get("documentPresets", []),
                                "layoutMode": Rules.load().output["mode"]})
            except Exception as exc:
                self.send_json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)
            return
        self.send_json({"error": "Not found"}, HTTPStatus.NOT_FOUND)

    def send_file(self, path: Path, content_type: str | None = None):
        if not path.exists():
            self.send_json({"error": "文件不存在"}, HTTPStatus.NOT_FOUND)
            return
        payload = path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type or mimetypes.guess_type(path.name)[0] or "application/octet-stream")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

    def read_json(self):
        length = int(self.headers.get("Content-Length", "0"))
        if length > MAX_BODY:
            raise ValueError("请求体过大（上限 50 MB）")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8")) if raw else {}

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            body = self.read_json()
            if path == "/api/convert":
                rows = body.get("rows")
                if not isinstance(rows, list):
                    raise ValueError("rows 必须是二维数组")
                self.send_json(convert_rows(rows, body.get("sheetName", "Sheet1"), layout_mode=body.get("layoutMode")))
                return
            if path == "/api/convert-workbook":
                encoded = body.get("workbookBase64")
                if not encoded:
                    raise ValueError("缺少 workbookBase64")
                selected, names, results, empty_sheets = convert_selected_sheets(
                    base64.b64decode(encoded), body.get("sheetName"), bool(body.get("allSheets")), body.get("layoutMode"))
                markdown = "\n\n".join(f"# {result['sheetName']}\n\n{result['markdown']}" for result in results)
                self.send_json({"sheetName": selected, "sheets": names, "markdown": markdown,
                                "results": results, "emptySheets": empty_sheets})
                return
            if path == "/api/convert-workbook-to-word":
                encoded = body.get("workbookBase64")
                if not encoded:
                    raise ValueError("缺少 workbookBase64")
                data = base64.b64decode(encoded)
                output = BytesIO()
                template = body.get("template", FORMAL_TEMPLATE)
                title = safe_name(body.get("filename", "试验卡"))
                if template == FORMAL_TEMPLATE:
                    from formal_word import create_formal_document
                    options = validate_document_options(body.get("documentOptions"))
                    all_sheets = bool(body.get("allSheets"))
                    selected, _, results, empty_sheets = convert_selected_sheets(
                        data, body.get("sheetName"), all_sheets, body.get("layoutMode"))
                    if len(empty_sheets) == len(results):
                        scope = "全部工作表均" if all_sheets else f"工作表「{selected}」"
                        raise ValueError(f"{scope}未识别到条件项，不能导出正式工程说明书。")
                    source_name = safe_name(body.get("sourceFilename"), "未提供源文件名")
                    create_formal_document(results, options, title=title, source_name=source_name,
                                           empty_sheets=empty_sheets).save(output)
                else:
                    template_path = ROOT / "templates" / Path(str(template)).name if template else None
                    if template_path is not None and not template_path.is_file():
                        raise ValueError("所选 Word 模板不存在")
                    convert_workbook_to_docx(BytesIO(data), output, template_path, body.get("sheetName"),
                                             bool(body.get("allSheets", False)), title=title,
                                             layout_mode=body.get("layoutMode"))
                self.send_bytes(output.getvalue(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document", safe_name(body.get("filename", "试验卡")) + ".docx")
                return
            if path in ("/api/convert-to-word", "/api/render-template"):
                raise ValueError("该接口已移除：请使用 /api/convert-workbook-to-word，Excel 会直接生成 Word")
            self.send_json({"error": "Not found"}, HTTPStatus.NOT_FOUND)
        except Exception as exc:
            self.send_json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)


def run():
    try:
        server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    except OSError as exc:
        if exc.errno not in (errno.EACCES, errno.EADDRINUSE) and getattr(exc, "winerror", None) not in (10013, 10048):
            raise
        print(f"端口 {PORT} 不可用，正在选择其他本机端口……", flush=True)
        server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    url = f"http://127.0.0.1:{server.server_port}/"
    print(f"ExpCard 已启动：{url}", flush=True)
    print("请保持此窗口打开；关闭窗口即可停止工具。", flush=True)
    if os.environ.get("NO_BROWSER") != "1":
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    run()
