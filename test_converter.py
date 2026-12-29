import unittest
from io import BytesIO

from docx import Document
from openpyxl import Workbook
from converter import ExpCardParser, SheetRows, convert_rows, make_document, convert_workbook_to_docx, read_workbook
from logic_model import Rules, RulesError, Block, classify_tree
from document_layout import plan_document
from word_style import BODY_INDENT_PT, DEPTH_STEP_PT, MARKER_WIDTH_PT, create_engineering_document


class QualifiedLogicTests(unittest.TestCase):
    def test_merged_pulse_group_keeps_first_and_following_operands(self):
        rows = [
            ["三、远程启动控制"],
            ["试验内容"],
            ["1.相或"],
            ["序号", "条件内容", None, None, "定值", "条件确认"],
            [1, "干物抑尘启动按钮", None, None, None, "是□"],
            [2, "与，脉冲3秒", "干物抑尘联锁按钮", None, None, "是□"],
            [None, None, "压力检测75度（翻）", None, None, "是□"],
            ["试验恢复"],
        ]
        result = convert_rows(rows)
        self.assertIn("1. 干物抑尘启动按钮\n2. 原分组限定：与，脉冲3秒\n    a. 干物抑尘联锁按钮\n    b. 压力检测75度（翻）", result["markdown"])
        self.assertNotIn("是□", result["markdown"])
        group = result["blocks"][-1]
        self.assertEqual(group["logic"], "与，脉冲3秒")
        self.assertEqual([child["text"] for child in group["children"]],
                         ["干物抑尘联锁按钮", "压力检测75度（翻）"])

    def test_group_stops_before_next_number(self):
        result = convert_rows([[1, "与，脉冲5秒", "A"], [None, None, "B"],
                               [2, "C"]])
        self.assertEqual(result["markdown"], "1. 原分组限定：与，脉冲5秒\n    a. A\n    b. B\n2. C")

    def test_single_operand_does_not_lose_qualifier(self):
        result = convert_rows([[1, "与，脉冲3秒", "A"]])
        self.assertEqual(result["markdown"], "1. A（与，脉冲3秒）")


class MergeAwareTests(unittest.TestCase):
    def test_signal_names_follow_header_and_inherited_columns(self):
        rows = SheetRows([
            ['试验内容'], ['1.相与'], ['序号', '条件内容', None, '信号名称', '定值'],
            [1, '故障描述', None, 'DEV_01'], [2, 'DEV_02（取反）', None, 'DEV_02'],
            [3, None, None, 'DEV_03'], ['2.相或'], [1, '延时5秒', None, 'DEV_04'],
            ['3.相与'], ['序号', '条件内容', None, '定值'], [1, '其他条件', '保持原样'],
        ], {(3, 1): (3, 2)})
        result = convert_rows(rows)
        lines = [line for line in result['layout'] if line['kind'] == 'item']
        self.assertEqual([line['text'] for line in lines[:4]],
                         ['故障描述（DEV_01）', 'DEV_02（取反）', 'DEV_03', '延时5秒（DEV_04）'])
        self.assertEqual([line['marker'] for line in lines[:4]], ['1.', '2.', '3.', '1.'])
        self.assertEqual(lines[0]['source'], 'B4:C4')
        self.assertEqual(lines[0]['signalSources'], ['D4'])
        self.assertEqual(lines[1]['signalSources'], ['D5'])
        self.assertEqual(lines[2]['source'], 'D6')
        self.assertNotIn('signalSources', lines[2])
        self.assertEqual(lines[3]['signalSources'], ['D8'])
        self.assertNotIn('signalSources', lines[-1])
        self.assertEqual(result['blocks'][1]['text'], '故障描述')
        self.assertEqual(result['blocks'][1]['metadata'], {'signalName': 'DEV_01', 'signalSource': 'D4'})

    def test_signal_metadata_keeps_boolean_group_and_does_not_pair_ambiguous_rows(self):
        rows = SheetRows([
            ['试验内容'], ['1.相与'], ['序号', '条件内容', None, None, '信号名称', '定值'],
            [1, '与', '状态A', None, 'DEV_A'], [None, None, '状态B', None, 'DEV_B'],
            [2, '描述A', '描述B', None, 'DEV_C'],
            [3, '或', None, None, 'DEV_D'],
            [4, '跨行描述', None, None, 'DEV_E'], [None, None, None, None, 'DEV_F'],
        ], {(3, 1): (4, 1), (7, 1): (8, 1)})
        for mode in ('auto', 'inline', 'hierarchy'):
            result = convert_rows(rows, layout_mode=mode)
            group, ambiguous, operator, merged = [b for b in result['blocks'] if b['kind'] == 'item']
            self.assertEqual(group['semanticType'], 'and')
            self.assertEqual([b['metadata']['signalName'] for b in group['children']], ['DEV_A', 'DEV_B'])
            self.assertEqual(ambiguous['children'][0]['children'][0]['text'], 'DEV_C')
            self.assertEqual(operator['children'][0]['text'], 'DEV_D')
            self.assertEqual([b['text'] for b in merged['children']], ['DEV_E', 'DEV_F'])
            coords = [s for l in result['layout'] for s in l.get('signalSources', [])]
            self.assertEqual(coords, ['E4', 'E5'])

    def test_signal_name_is_not_deduplicated_against_identifier_substring(self):
        result = convert_rows([['序号', '条件内容', '信号名称', '定值'],
                               [1, 'DEV_10（取反）', 'DEV_1']])
        self.assertEqual(result['layout'][0]['text'], 'DEV_10（取反）（DEV_1）')

    def test_shared_header_across_subtitles_and_card_boundaries(self):
        rows = SheetRows([
            ['九十九、设备A'], ['试验条件'], ['序号', '试验条件内容', None, '条件确认'],
            [1, '不输出的准备条件'], ['试验内容'], ['1.自动启条件（与）'],
            ['序号', '条件内容', None, '定值', '条件确认'], [1, '启动信号', None, None, '是□'],
            ['2.自动停条件'], [1, '停止信号，120S延时，2S脉冲', None, None, '是□'],
            ['3.保护停条件'], [1, '相或', '故障A', None, '是□'], [None, None, '故障B'],
            ['试验恢复'], [1, '不输出的恢复步骤'],
            ['一百、设备B'], ['试验内容'], ['1.相与'],
            ['序号', None, '条件内容', '定值'], [1, '非条件列', '设备B启动'],
            ['2.自动停条件'], [1, '非条件列', '设备B停止'],
            ['试验恢复'], [1, None, '不输出的恢复步骤'],
        ], {(11, 1): (12, 1)})
        result = convert_rows(rows)
        lines = result['layout']
        self.assertEqual([l['text'] for l in lines if l['kind'] == 'title'], ['九十九、设备A', '一百、设备B'])
        self.assertEqual([l['text'] for l in lines if l['kind'] == 'item'], [
            '启动信号', '停止信号，120S延时，2S脉冲', '（故障A 或 故障B）', '设备B启动', '设备B停止'])
        self.assertEqual([l['source'] for l in lines if l['kind'] == 'item'], ['B8', 'B10', 'B12:B13', 'C20', 'C22'])
        self.assertEqual([(r['startRow'],r['endRow'],r['startCol'],r['endCol']) for r in result['conditionRanges']],
                         [(7,8,2,3),(10,10,2,3),(12,13,2,3),(19,20,3,3),(22,22,3,3)])
        self.assertEqual(result['warnings'], [])

    def test_shared_header_is_not_inherited_into_new_card_without_header(self):
        rows = SheetRows([
            ['一、设备A'], ['试验内容'], ['序号','条件内容','定值'], [1,'信号A'],
            ['试验恢复'], ['二、设备B'], ['试验内容'], ['1.相或'], [1,'未定义列范围'],
            ['序号','条件内容','定值'], [1,'信号B'],
        ], {})
        result = convert_rows(rows)
        self.assertEqual([l['text'] for l in result['layout'] if l['kind']=='item'], ['信号A','信号B'])

    def test_recursive_nested_group_spanning_numbered_rows(self):
        rows = SheetRows([
            ["一、控制"], ["试验内容"], ["1.相与"],
            ["序号", "条件内容", None, None, "定值", "条件确认"],
            [1, "相或", "A", None, None, "是□"],
            [2, None, "相与", "B", None, "是□"],
            [3, None, None, "C", None, "是□"],
            [4, "D", None, None, None, "是□"],
            ["试验恢复"], [1, "不要输出"],
        ], {(4, 1): (6, 1), (5, 2): (6, 2), (4, 2): (4, 3), (7, 1): (7, 3)})
        result = convert_rows(rows)
        self.assertIn("1. （A 或 （B 且 C））\n2. D", result["markdown"])
        self.assertNotIn("不要输出", result["markdown"])
        self.assertEqual(result["warnings"], [])
        group = result["blocks"][2]
        self.assertEqual(group["source"], "B5:B7")
        self.assertEqual(group["children"][1]["source"], "C6:C7")

    def test_dynamic_columns_named_group_and_blank_number(self):
        rows = SheetRows([
            ["实际标题"], ["试验条件"], ["序号", "条件内容", None, "定值"],
            [1, "不转换"], ["试验内容"], ["1.相或"],
            ["序号", "条件内容", None, None, None, None, None, "定值", "条件确认", "备注"],
            [1, "命名组", "相与", "相或", "相与", "相或", "G列条件", None, "是□"],
            [2, None, None, None, None, None, "尾部条件", None, "是□"],
            [3, None, None, None, None, None, None, None, "是□"],
            ["试验恢复"],
        ], {(7, col): (8, col) for col in range(1, 6)})
        result = convert_rows(rows)
        self.assertIn("## 实际标题", result["markdown"])
        self.assertIn("G列条件", result["markdown"])
        self.assertIn("尾部条件", result["markdown"])
        self.assertTrue(any(line["depth"] == 5 and line["text"] == "G列条件" for line in result["layout"]))
        self.assertNotIn("不转换", result["markdown"])
        self.assertNotIn("是□", result["markdown"])
        self.assertEqual({w['source'] for w in result['warnings']}, {"B8:B9"})

    def test_workbook_and_direct_docx_have_same_recursive_content(self):
        rows = SheetRows([["一、测试"], ["试验内容"], ["1.相与"],
                          ["序号", "条件内容", None, None, "定值", "条件确认"],
                          [1, "相或", "相与", "A"], [2, None, None, "B"],
                          [3, None, "C"], ["试验恢复"]],
                         {(4, 1): (6, 1), (4, 2): (5, 2), (6, 2): (6, 3)})
        result = convert_rows(rows)
        stream = BytesIO()
        make_document(None, stream, {"TITLE": "测试"}, ExpCardParser(rows).parse())
        stream.seek(0)
        expected = "1. （（A 且 B） 或 C）"
        self.assertIn(expected, result["markdown"])
        self.assertIn(expected, [p.text.replace('\t', ' ', 1) for p in Document(stream).paragraphs])


class RefactoredModelTests(unittest.TestCase):
    def setUp(self):
        self.rules = Rules.load()

    def test_types_and_no_invented_semantics(self):
        labels = ["相与", "相或", "与，脉冲3秒", "R优先", "翻车机震打器工作1", "相于", "或取反"]
        blocks = [Block("item", logic=label, source=f"B{i + 1}",
                        children=[Block("item", "A"), Block("item", "B")]) for i, label in enumerate(labels)]
        classified = classify_tree(blocks, self.rules)
        self.assertEqual([node.semantic_type for node in classified],
                         ["and", "or", "qualified", "special", "named", "unknown", "unknown"])
        self.assertEqual([node.logic for node in classified], labels)
        self.assertEqual(classified[0].children[0].semantic_type, "signal")
        self.assertFalse(classified[3].needs_review)
        self.assertTrue(classified[3].metadata["structureConfirmed"])
        for node in classified[4:]:
            self.assertTrue(node.needs_review)
        self.assertFalse(blocks[0].semantic_type)
        self.assertFalse(self.rules.is_logic("与，普通条件"))
        self.assertEqual(classify_tree([Block("item", "翻车机震打器工作1")], self.rules)[0].semantic_type, "signal")

    def test_render_modes_use_same_structure_and_qualifier(self):
        rows = SheetRows([
            ["一、测试"], ["试验内容"], ["序号", "条件内容", None, "定值"],
            [1, "与，脉冲3秒", "A"], [2, None, "B"], ["试验恢复"],
        ], {(3, 1): (4, 1)})
        auto = convert_rows(rows, layout_mode="auto")
        inline = convert_rows(rows, layout_mode="inline")
        hierarchy = convert_rows(rows, layout_mode="hierarchy")
        self.assertEqual(auto["blocks"], hierarchy["blocks"])
        self.assertEqual(auto["markdown"], inline["markdown"])
        self.assertIn("原分组限定：与，脉冲3秒\n    a. A\n    b. B", inline["markdown"])
        self.assertIn("原分组限定：与，脉冲3秒", hierarchy["markdown"])
        self.assertEqual([line["depth"] for line in hierarchy["layout"] if line["kind"] == "item"], [0, 1, 1])
        self.assertEqual(hierarchy["sourceRows"][3][1], "与，脉冲3秒")
        self.assertEqual(hierarchy["sourceMerges"][0], {"range": "B4:B5", "startRow": 4, "endRow": 5, "startCol": 2, "endCol": 2})
        self.assertTrue(all(line["nodeId"] for line in hierarchy["layout"]))

    def test_configured_table_labels_and_operator_aliases(self):
        import copy
        data = copy.deepcopy(self.rules.raw)
        data["table"]["header"] = "编号"
        data["table"]["conditionColumn"] = "逻辑条件"
        data["table"]["stopColumns"] = ["核对"]
        data["table"]["contentSection"] = "逻辑验证"
        data["aliases"]["并且"] = "且"
        data["output"]["mode"] = "hierarchy"
        rules = Rules.from_mapping(data)
        result = convert_rows(SheetRows([["一、测试"], ["逻辑验证"],
            ["编号", "逻辑条件", None, "核对"], [1, "并且", "A", "确认"],
            [2, None, "B", "确认"], ["试验恢复"]], {(3, 1): (4, 1)}), rules=rules)
        self.assertIn("以下条件同时满足（且）", result["markdown"])
        self.assertNotIn("确认", result["markdown"])
        self.assertEqual(result["blocks"][-1]["semanticType"], "and")
        self.assertEqual(result["layoutMode"], "hierarchy")

    def test_confirmed_r_descendant_keeps_hierarchy_without_warning(self):
        root = Block("item", logic="相或", children=[Block("item", "A"),
                Block("item", logic="R优先", children=[Block("item", "B"), Block("item", "C")])])
        nodes = classify_tree([root], self.rules)
        for mode in ("auto", "inline", "hierarchy"):
            lines = plan_document(nodes, {"mode": mode})
            self.assertTrue(any(line.text == "R优先" for line in lines))
            self.assertFalse(any("复核" in line.text for line in lines))
            self.assertTrue(any(line.text == "B" and line.depth >= 1 for line in lines))

    def test_unconfirmed_special_r_still_warns(self):
        root = Block("item", logic="R1", children=[Block("item", "A"), Block("item", "B")])
        node = classify_tree([root], self.rules)[0]
        self.assertTrue(node.needs_review)
        self.assertTrue(any("复核" in line.text for line in plan_document([node])))

    def test_duplicate_titles_and_empty_conditions_are_accepted(self):
        rows = SheetRows([
            ["一、同名设备"], ["试验内容"], ["1.相或"],
            ["序号", "条件内容", "定值", "条件确认"],
            [1, "信号A", None, "是□"], [2, None, None, "是□"],
            ["试验恢复"], ["二、同名设备"], ["试验内容"], ["1.相与"],
            ["序号", "条件内容", "定值", "条件确认"], [1, "信号B"],
        ], {})
        result = convert_rows(rows)
        self.assertEqual(result["warnings"], [])
        self.assertEqual([b["text"] for b in result["blocks"] if b["kind"] == "title"], ["一、同名设备", "二、同名设备"])
        self.assertEqual([b["text"] for b in result["blocks"] if b["kind"] == "item"], ["信号A", "信号B"])

    def test_rules_reject_invalid_regex_and_layout(self):
        import copy
        for section, field, value in [("table", "titlePatterns", ["["]),
                                      ("output", "mode", "invalid"),
                                      ("output", "max_inline_length", 0)]:
            data = copy.deepcopy(self.rules.raw)
            data[section][field] = value
            with self.assertRaises(RulesError):
                Rules.from_mapping(data)

    def test_memory_workbook_to_word_same_layout_all_modes(self):
        workbook = Workbook()
        sheet = workbook.active
        for row in [["一、测试"], ["试验内容"], ["序号", "条件内容", None, "定值"],
                    [1, "与，脉冲3秒", "A"], [2, None, "B"], ["试验恢复"]]:
            sheet.append(row)
        sheet.merge_cells("B4:B5")
        source = BytesIO()
        workbook.save(source)
        names, rows = read_workbook(BytesIO(source.getvalue()))
        for mode in ["auto", "inline", "hierarchy"]:
            result = convert_rows(rows[names[0]], layout_mode=mode)
            output = BytesIO()
            convert_workbook_to_docx(BytesIO(source.getvalue()), output, layout_mode=mode)
            output.seek(0)
            lines = [line for line in result["layout"] if line["kind"] == "item"]
            paragraphs = [p for p in Document(output).paragraphs if p.style.name == "Normal"]
            self.assertEqual([p.text.replace('\t', ' ', 1) for p in paragraphs], [f"{line['marker']} {line['text']}" for line in lines])
            self.assertEqual([p.paragraph_format.left_indent.pt for p in paragraphs], [BODY_INDENT_PT + DEPTH_STEP_PT * line["depth"] for line in lines])
            self.assertTrue(all(p.paragraph_format.first_line_indent.pt == -MARKER_WIDTH_PT for p in paragraphs))


class WordStyleTests(unittest.TestCase):
    def test_builtin_document_structure_and_pagination(self):
        from document_layout import LayoutLine
        lines = [LayoutLine('sheet', '工作表'), LayoutLine('title', '设备'),
                 LayoutLine('subtitle', '启动条件'), LayoutLine('item', '以下条件同时满足（且）', 0, '1.'),
                 LayoutLine('item', '信号A', 1, 'a.'), LayoutLine('item', '信号B【需复核】', 1, 'b.')]
        doc = create_engineering_document('试验卡', lines)
        self.assertEqual([p.style.name for p in doc.paragraphs[:4]], ['Title','Heading 1','Heading 2','Heading 3'])
        self.assertEqual(round(doc.sections[0].page_width.mm), 210)
        self.assertEqual(round(doc.sections[0].page_height.mm), 297)
        self.assertEqual(doc.styles['Normal'].font.size.pt, 12)
        self.assertTrue(doc.paragraphs[4].paragraph_format.keep_with_next)
        self.assertTrue(doc.paragraphs[5].paragraph_format.keep_with_next)
        self.assertFalse(doc.paragraphs[6].paragraph_format.keep_with_next)
        self.assertTrue(doc.paragraphs[4].runs[1].bold)
        self.assertEqual(str(doc.paragraphs[6].runs[-1].font.color.rgb), '805326')
        self.assertIn('NUMPAGES', doc.sections[0].footer._element.xml)


if __name__ == "__main__":
    unittest.main()
