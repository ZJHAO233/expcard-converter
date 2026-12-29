"""Regression tests for the approved engineering-document export preset."""
import unittest
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from app import validate_document_options
from formal_word import create_formal_document, formal_condition_text
from converter import SheetRows, convert_rows


class FormalWordTests(unittest.TestCase):
    def test_formal_preserves_layout_and_native_lists(self):
        rows = SheetRows([
            ['一、设备A'], ['试验内容'], ['1.启动条件（与）'],
            ['序号', '条件内容', None, '定值'],
            [1, '相与', 'A'], [2, None, 'B'], [3, 'C'],
            ['试验恢复'],
        ], {(4, 1): (5, 1)})
        for mode in ('auto', 'inline', 'hierarchy'):
            result = convert_rows(rows, '工作表A', layout_mode=mode)
            opts = {'projectName': '示例工程', 'documentTitle': '设备控制逻辑说明', 'documentCode': 'TEST-01', 'version': '样稿'}
            d = create_formal_document([result], opts, title='文件名', source_name='输入.xlsx')
            stream = BytesIO()
            d.save(stream)
            check = Document(stream)
            lines = [line for line in result['layout'] if line['kind'] == 'item']
            paragraphs = [p for p in check.paragraphs if p.style.name == 'Logic Condition']
            self.assertEqual([p.text for p in paragraphs], [formal_condition_text(line['text']) for line in lines])
            self.assertEqual([p._p.pPr.numPr.ilvl.val for p in paragraphs], [line['depth'] for line in lines])
            # Level 0 uses parenthesized numbers, not the same 1. marker as
            # source headings; the remaining list levels alternate formats.
            numbering = check.part.numbering_part.element
            num_id = paragraphs[0]._p.pPr.numPr.numId.val
            num = next(n for n in numbering.findall(qn('w:num')) if n.get(qn('w:numId')) == str(num_id))
            abstract_id = num.find(qn('w:abstractNumId')).get(qn('w:val'))
            abstract = next(n for n in numbering.findall(qn('w:abstractNum')) if n.get(qn('w:abstractNumId')) == abstract_id)
            self.assertEqual([l.find(qn('w:lvlText')).get(qn('w:val')) for l in abstract.findall(qn('w:lvl'))][:5], ['(%1)', '%2.', '%3)', '○', '•'])
            self.assertTrue(check.styles['Heading 3'].font.bold)
            self.assertTrue(all(p.paragraph_format.first_line_indent.pt == -24 for p in paragraphs))
            self.assertEqual(len({p._p.pPr.numPr.numId.val for p in paragraphs}), 1)
            self.assertEqual(check.core_properties.title, opts['documentTitle'])
            self.assertIn('输入.xlsx', check._element.xml)
            self.assertIn('TOC', check._element.xml)
            self.assertIn('PAGEREF', check._element.xml)
            self.assertEqual(check.settings.element.find(qn('w:updateFields')).get(qn('w:val')), 'true')
            self.assertIn('NUMPAGES', check.sections[0].footer._element.xml)
            logo_path = Path(__file__).parent / 'assets' / 'engineering-logo.png'
            logo = logo_path.read_bytes() if logo_path.is_file() else None
            for h in (check.sections[0].header, check.sections[0].first_page_header):
                self.assertIn('TEST-01', h._element.xml)
                self.assertEqual(len(h.tables[0].columns), 3)
                images = [r.target_part.blob for r in h.part.rels.values() if r.reltype.endswith('/image')]
                if logo is None:
                    self.assertEqual(h.tables[0].cell(0, 0).text, '工程文件')
                    self.assertEqual(images, [])
                else:
                    self.assertIn(logo, images)

    def test_metadata_and_warning_appendix(self):
        result = {'sheetName': '测试页', 'layout': [{'kind': 'item', 'text': '原分组【需复核】', 'depth': 0}], 'warnings': [{'source': 'B2', 'message': '逻辑含义待确认，保留原文及结构。'}]}
        check = create_formal_document([result], {}, title='文件名', source_name='来源.xlsx')
        self.assertIn('待填写', check._element.xml)
        self.assertIn('来源.xlsx', check._element.xml)
        self.assertIn('待填写', check.sections[0].header._element.xml)
        self.assertEqual([c.text for c in check.tables[-1].rows[1].cells], ['测试页', 'B2', '逻辑含义待确认，保留原文及结构。'])
        self.assertIn('原分组【含义未明确】', check._element.xml)
        self.assertNotIn('复核', check._element.xml)
        self.assertNotIn('复核', check.core_properties.keywords)
        self.assertIn('附录A  原表说明', check._element.xml)
        self.assertNotIn('样式评审稿', check._element.xml)
        self.assertNotIn('西宁', check._element.xml)
        clean = create_formal_document([{'sheetName': '测试页', 'layout': [], 'warnings': []}], {}, title='文件名', source_name='来源.xlsx')
        self.assertNotIn('附录A', clean._element.xml)

    def test_validation(self):
        self.assertEqual(validate_document_options({'projectName': ' 项目 ', 'extra': True}), {'projectName': '项目'})
        for bad in ([], {'projectName': 1}, {'projectName': '字'*241}, {'basis': 'invalid\x01text'}):
            with self.assertRaises(ValueError):
                validate_document_options(bad)

    def test_reference_cover_and_general_metadata(self):
        opts = {'projectName':'封面工程', 'documentTitle':'封面标题',
                'headerTitle':'页眉标题', 'headerProject':'页眉工程',
                'date':'2026年xx月xx日', 'revisionDate':'', 'revisionAuthor':'',
                'overview':'概述第一段\n概述第二段', 'basis':'实际编制依据',
                'hardware':'控制器配置如下：\nCU24 示例\nCU30 示例'}
        doc = create_formal_document([{'sheetName':'系统', 'layout':[], 'warnings':[]}],
                                     validate_document_options(opts), title='文件名', source_name='源.xlsx')
        texts = [p.text for p in doc.paragraphs]
        self.assertEqual(texts[:5], ['封面工程', '封面标题', '批准：', '审核：', '编写：'])
        for p in doc.paragraphs[:2]:
            self.assertEqual(p.runs[0].font.size.pt, 22)
            self.assertEqual(p.runs[0]._r.rPr.rFonts.get(qn('w:eastAsia')), '黑体')
        self.assertFalse(doc.sections[0].different_first_page_header_footer)
        self.assertIn('NUMPAGES', doc.sections[0].footer._element.xml)
        self.assertIn('页眉标题', doc.sections[0].header._element.xml)
        self.assertIn('页眉工程', doc.sections[0].header._element.xml)
        self.assertEqual([c.text for c in doc.tables[0].rows[1].cells][1:3], ['', ''])
        self.assertTrue(next(p for p in doc.paragraphs if p.text=='版本控制').paragraph_format.page_break_before)
        for text in ('概述第一段', '概述第二段', 'CU24 示例', 'CU30 示例'):
            self.assertEqual(next(p for p in doc.paragraphs if p.text==text).paragraph_format.first_line_indent.pt, 24)
        self.assertIn('本说明书由《源.xlsx》试验卡转换整理而成。正式编制依据：实际编制依据', texts)


if __name__ == '__main__':
    unittest.main()
