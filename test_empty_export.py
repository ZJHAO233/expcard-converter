"""Exercise the actual workbook preview and formal Word HTTP endpoints."""
import base64
import json
import threading
import unittest
from http import HTTPStatus
from http.client import HTTPConnection
from http.server import ThreadingHTTPServer
from io import BytesIO

from docx import Document
from openpyxl import Workbook

from app import Handler


class QuietHandler(Handler):
    def log_message(self, *_args):
        pass


def workbook_base64(*sheets):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, rows in sheets:
        sheet = workbook.create_sheet(name)
        for row in rows:
            sheet.append(row)
    stream = BytesIO()
    workbook.save(stream)
    workbook.close()
    return base64.b64encode(stream.getvalue()).decode("ascii")


class EmptyExportTests(unittest.TestCase):
    def setUp(self):
        server = ThreadingHTTPServer(("127.0.0.1", 0), QuietHandler)
        self.addCleanup(server.server_close)
        thread = threading.Thread(target=server.serve_forever, kwargs={"poll_interval": 0.01})
        thread.start()
        self.addCleanup(thread.join)
        self.addCleanup(server.shutdown)
        self.port = server.server_port
        self.headings_only = ("仅标题", [["一、空表装置"], ["试验内容"], ["1.启动条件（与）"],
                                            ["序号", "条件内容", "定值"], ["试验恢复"]])
        self.formula_only = ("公式待核对", [["=1+1"]])
        self.mixed = workbook_base64(self.headings_only, ("甲表", [[1, "甲设备就绪"]]),
                                     self.formula_only, ("乙表", [[1, "乙设备就绪"]]))

    def post(self, endpoint, workbook, **options):
        conn = HTTPConnection("127.0.0.1", self.port, timeout=5)
        try:
            body = json.dumps({"workbookBase64": workbook, **options}, ensure_ascii=False).encode("utf-8")
            conn.request("POST", f"/api/{endpoint}", body, {"Content-Type": "application/json"})
            response = conn.getresponse()
            return response.status, response.getheader("Content-Type"), response.read()
        finally:
            conn.close()

    def test_single_sheet_with_headings_but_no_conditions_is_rejected(self):
        status, _, payload = self.post("convert-workbook", self.mixed, sheetName="仅标题")
        self.assertEqual(status, HTTPStatus.OK)
        preview = json.loads(payload)
        self.assertIn("空表装置", preview["markdown"])
        self.assertEqual(preview["emptySheets"], ["仅标题"])
        status, content_type, payload = self.post("convert-workbook-to-word", self.mixed, sheetName="仅标题")
        self.assertEqual(status, HTTPStatus.BAD_REQUEST)
        self.assertIn("application/json", content_type)
        message = json.loads(payload)["error"]
        self.assertIn("仅标题", message)
        self.assertIn("未识别到条件项", message)

    def test_entirely_empty_workbook_is_rejected(self):
        empty = workbook_base64(self.headings_only, ("全空", []), self.formula_only)
        status, _, payload = self.post("convert-workbook-to-word", empty, allSheets=True)
        self.assertEqual(status, HTTPStatus.BAD_REQUEST)
        self.assertIn("全部工作表均未识别到条件项", json.loads(payload)["error"])

    def test_mixed_workbook_lists_empty_sheets_only_in_appendix(self):
        status, _, payload = self.post("convert-workbook", self.mixed, allSheets=True)
        self.assertEqual(status, HTTPStatus.OK)
        self.assertEqual(json.loads(payload)["emptySheets"], ["仅标题", "公式待核对"])
        status, content_type, payload = self.post("convert-workbook-to-word", self.mixed, allSheets=True)
        self.assertEqual(status, HTTPStatus.OK)
        self.assertIn("wordprocessingml.document", content_type)
        doc = Document(BytesIO(payload))
        self.assertEqual([p.text for p in doc.paragraphs if p.style.name == "Logic Condition"],
                         ["甲设备就绪", "乙设备就绪"])
        self.assertEqual([p.text for p in doc.paragraphs if p.style.name == "Heading 1"],
                         ["1. 总则", "2. 甲表", "3. 乙表", "附录A  原表说明"])
        self.assertEqual(["".join(p._p.xpath("./w:hyperlink//w:t/text()"))
                          for p in doc.paragraphs if p.style.name == "TOC 1"],
                         ["1. 总则", "2. 甲表", "3. 乙表", "附录A  原表说明"])
        self.assertNotIn("空表装置", doc._element.xml)
        self.assertNotIn("仅标题", "\n".join(p.text for p in doc.paragraphs))
        appendix_rows = [[cell.text for cell in row.cells] for row in doc.tables[-1].rows]
        self.assertEqual([row[0] for row in appendix_rows[1:]], ["仅标题", "公式待核对", "公式待核对"])
        for row in appendix_rows[1:3]:
            self.assertEqual(row[1], "—")
            self.assertIn("未编入正文", row[2])
        self.assertEqual(appendix_rows[-1][1], "A1")
        self.assertIn("缓存值", appendix_rows[-1][2])

    def test_nonempty_single_and_legacy_exports_keep_existing_behavior(self):
        status, _, payload = self.post("convert-workbook-to-word", self.mixed, sheetName="甲表")
        self.assertEqual(status, HTTPStatus.OK)
        clean = Document(BytesIO(payload))
        self.assertIn("甲设备就绪", clean._element.xml)
        self.assertNotIn("附录A", clean._element.xml)

        status, _, payload = self.post("convert-workbook-to-word", self.mixed, sheetName="仅标题", template="")
        self.assertEqual(status, HTTPStatus.OK)
        self.assertIn("空表装置", Document(BytesIO(payload))._element.xml)


if __name__ == "__main__":
    unittest.main()
