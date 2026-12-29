"""Regression fixtures that pass real in-memory XLSX/DOCX through public APIs."""
import unittest
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook

from converter import convert_rows, read_workbook
from formal_word import create_formal_document


HEADER = ['序号', '条件内容', None, None, '定值', '条件确认', '备注']
MODES = ('auto', 'inline', 'hierarchy')


def excel_results(rows, merges=(), modes=('auto',), *, formats=()):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = '试验样例'
    for row in rows:
        sheet.append(row)
    for cell_range in merges:
        sheet.merge_cells(cell_range)
    for address, number_format in formats:
        sheet[address].number_format = number_format
    with BytesIO() as stream:
        workbook.save(stream)
        workbook.close()
        stream.seek(0)
        names, inputs = read_workbook(stream)
    return {mode: convert_rows(inputs[names[0]], names[0], layout_mode=mode) for mode in modes}


def walk(nodes):
    for node in nodes:
        yield node
        yield from walk(node.get('children') or [])


def annotations(node):
    return node.get('metadata', {}).get('annotations', [])


def logic_items(result):
    return [node for node in result['blocks'] if node['kind'] == 'item']


def condition_texts(result):
    return '\n'.join(line['text'] for line in result['layout'] if line['kind'] == 'item')


class ExcelLogicRegressionTests(unittest.TestCase):
    def test_numeric_setpoints_preserve_common_display_formats(self):
        result = excel_results([
            ['一、定值显示'], ['试验内容'], HEADER,
            [1, '高液位', None, None, 0.75], [2, '低压力', None, None, 5],
            [3, '流量偏差', None, None, -1234.5], [4, '文字原值', None, None, '5.00 kPa'],
            [5, '包络值', None, None, 4], [6, '复杂格式', None, None, 3],
        ], formats=[('E4', '0.0%'), ('E5', '0.00" kPa"'), ('E6', '#,##0.00'),
                    ('E8', '0.0##'), ('E9', '[Red][>2]0.00;0.000')])['auto']
        self.assertEqual([annotations(n)[0]['text'] if annotations(n) else None for n in logic_items(result)],
                         ['75.0%', '5.00 kPa', '-1,234.50', '5.00 kPa', '4.0', None])
        self.assertEqual([r[4] for r in result['sourceRows'][3:]],
                         ['75.0%', '5.00 kPa', '-1,234.50', '5.00 kPa', '4.0', '3'])
        self.assertTrue(any(w['source'] == 'E9' and '格式' in w['message'] for w in result['warnings']))
        with BytesIO() as stream:
            create_formal_document([result], {}, title='定值显示', source_name='样例.xlsx').save(stream)
            stream.seek(0)
            paragraphs = [p.text for p in Document(stream).paragraphs if p.style.name == 'Logic Condition']
        self.assertIn('75.0%', paragraphs[0])
        self.assertIn('5.00 kPa', paragraphs[1])
        self.assertNotIn('定值', paragraphs[-1])

    def test_legacy_header_cannot_use_an_unidentified_or_confirmation_column(self):
        result = excel_results([
            ['一、兼容表头'], ['试验内容'], ['序号', '异常表头', '逻辑', '内容', '定值', '条件确认', '备注'],
            [1, None, None, None, None, '是□', '不可入正文'],
            [2, '未识别列文字', None, '有效条件', '6', '是□'],
            [3, None, None, None, '7', '是□'],
            ['序号', '标题未知', None, None, '定值', '条件确认'],
            [1, '不可猜测条件', None, None, '8', '是□'],
        ])['auto']
        self.assertEqual(condition_texts(result), '有效条件')
        self.assertTrue(any(w['source'] == 'B5' for w in result['warnings']))
        self.assertTrue(any(w['source'] == 'B8' for w in result['warnings']))

    def test_same_row_unknown_hierarchy_does_not_receive_a_setpoint(self):
        result = excel_results([
            ['一、定值歧义'], ['试验内容'], HEADER,
            [1, '入口压力低', '出口压力低', None, '5.0 kPa'],
            [2, '下一条', None, None, '6.0 kPa'],
        ])['auto']
        group, following = logic_items(result)
        self.assertFalse(any(annotations(n) for n in walk([group])))
        self.assertEqual(annotations(following)[0]['text'], '6.0 kPa')
        self.assertTrue(any(w['source'] == 'E4' and '5.0 kPa' in w['message'] for w in result['warnings']))
        self.assertIn('入口压力低', result['markdown'])
        self.assertIn('出口压力低', result['markdown'])

    def test_setpoints_attach_only_to_the_proven_node_or_full_group(self):
        rows = [
            ['一、定值范围'], ['试验内容'], HEADER,
            [1, '泵出口压力高', None, None, '0.73 MPa'],
            [2, '相与', '水位低', None, '公共定值0.42 MPa'],
            [3, None, '流量低'],
            [4, '单一合并条件', None, None, '单项定值0.66 MPa'],
            [None],
            [5, '相或', '驱动故障', None, '歧义定值0.25 MPa'],
            [6, None, '超温故障'],
            [7, None, '断线故障'],
            [8, '相与', '过滤器压差高', None, '叶定值9.8 kPa'],
            [9, None, '滤网投入'],
            ['试验恢复'],
        ]
        merges = ('B5:B6', 'E5:E6', 'B7:B8', 'E7:E8', 'B9:B11', 'E9:E10', 'B12:B13')
        results = excel_results(rows, merges, MODES)
        for mode, result in results.items():
            with self.subTest(mode=mode):
                same_row, group, single, ambiguous, leaf_group = logic_items(result)
                self.assertEqual(same_row['text'], '泵出口压力高')
                self.assertEqual(group['operator'], '且')
                self.assertEqual(single['text'], '单一合并条件')
                self.assertEqual([c['text'] for c in ambiguous['children']], ['驱动故障', '超温故障', '断线故障'])
                leaf, sibling = leaf_group['children']
                self.assertEqual(leaf['text'], '过滤器压差高')
                self.assertFalse(annotations(leaf_group))
                self.assertFalse(annotations(sibling))
                for node, value, source in (
                    (same_row, '0.73 MPa', 'E4'),
                    (group, '公共定值0.42 MPa', 'E5:E6'),
                    (single, '单项定值0.66 MPa', 'E7:E8'),
                    (leaf, '叶定值9.8 kPa', 'E12'),
                ):
                    with self.subTest(source=source):
                        self.assertEqual([(a['text'], a['source'].split(':')[0]) for a in annotations(node)
                                          if a['kind'] == 'setpoint'], [(value, source.split(':')[0])])
                self.assertEqual(sum(a['kind'] == 'setpoint' for node in walk(logic_items(result))
                                     for a in annotations(node)), 4)
                text = condition_texts(result)
                for value in ('0.73 MPa', '公共定值0.42 MPa', '单项定值0.66 MPa', '叶定值9.8 kPa'):
                    self.assertEqual(text.count(value), 1, text)
                self.assertNotIn('歧义定值0.25 MPa', text)
                self.assertTrue(any(w['source'].split(':')[0] == 'E9' and '定值' in w['message']
                                    for w in result['warnings']), result['warnings'])

    def test_same_row_explicit_negation_and_bare_timing_modify_the_leaf(self):
        result = excel_results([
            ['一、单点修饰'], ['试验内容'], HEADER,
            [1, '安全门位置到位', '取反', '5s'],
            [2, '运行反馈'], ['试验恢复'],
        ])['auto']
        leaf, plain = logic_items(result)
        self.assertEqual(leaf['semanticType'], 'signal')
        self.assertEqual(leaf['text'], '安全门位置到位')
        self.assertFalse(leaf.get('children'))
        self.assertFalse(leaf['needsReview'])
        self.assertCountEqual([(a['kind'], a['text'], a['source']) for a in annotations(leaf)],
                              [('negation', '取反', 'C4'), ('timing', '5s', 'D4')])
        self.assertFalse(annotations(plain))
        rendered = [line['text'] for line in result['layout'] if line['kind'] == 'item']
        self.assertEqual(len(rendered), 2)
        for value in ('安全门位置到位', '取反', '5s'):
            self.assertIn(value, rendered[0])
        self.assertEqual(rendered[1], '运行反馈')

    def test_explicit_timing_labels_distinguish_delay_and_pulse(self):
        result = excel_results([
            ['一、已标明的时序'], ['试验内容'], HEADER,
            [1, '冷却许可', '延时5s'], [2, '检修命令', '脉冲2秒'], ['试验恢复'],
        ])['auto']
        delay, pulse = logic_items(result)
        self.assertEqual([delay['text'], pulse['text']], ['冷却许可', '检修命令'])
        self.assertTrue(all(node['semanticType'] == 'signal' and not node.get('children') for node in (delay, pulse)))
        self.assertEqual([(a['kind'], a['text'], a['source']) for node in (delay, pulse) for a in annotations(node)],
                         [('delay', '延时5s', 'C4'), ('pulse', '脉冲2秒', 'C5')])
        self.assertIn('延时5s', condition_texts(result))
        self.assertIn('脉冲2秒', condition_texts(result))

    def test_timed_or_group_renders_one_delay_for_three_operands(self):
        operands = ['第一保护动作', '第二保护动作', '第三保护动作']
        rows = [
            ['一、合并时序范围'], ['试验内容'], HEADER,
            [1, '或，延时5s', operands[0]], [2, None, operands[1]], [3, None, operands[2]],
            [4, '组外触发'], ['试验恢复'],
        ]
        for mode, result in excel_results(rows, ('B4:B6',), MODES).items():
            with self.subTest(mode=mode):
                group, outside = logic_items(result)
                self.assertEqual(group['operator'], '或')
                self.assertEqual([c['text'] for c in group['children']], operands)
                self.assertEqual(outside['text'], '组外触发')
                self.assertTrue(all(not annotations(c) for c in group['children']))
                self.assertEqual(condition_texts(result).count('延时5s'), 1, condition_texts(result))
                self.assertTrue(all(condition_texts(result).count(value) == 1 for value in operands))

    def test_subtitle_operators_are_explicit_and_items_stay_flat(self):
        rows = [
            ['一、小节作用域'], ['试验内容'], ['1.相或'], HEADER,
            [1, '故障甲'], [2, '故障乙'], ['2.启动允许（与）'],
            [1, '入口已开'], [2, '出口已开'], ['3.与保护信号有关的说明'],
            [1, '未指定运算符条件'], ['试验恢复'],
        ]
        result = excel_results(rows)['auto']
        first, second, unspecified = [node for node in result['blocks'] if node['kind'] == 'subtitle']
        self.assertEqual([first['operator'], second['operator'], unspecified['operator']], ['或', '且', ''])
        self.assertEqual([node.get('metadata', {}).get('scope') for node in (first, second)], ['section', 'section'])
        self.assertFalse(unspecified.get('metadata', {}).get('scope'))
        self.assertEqual([node['text'] for node in logic_items(result)],
                         ['故障甲', '故障乙', '入口已开', '出口已开', '未指定运算符条件'])

    def test_left_gap_does_not_clip_a_right_side_vertical_group(self):
        rows = [
            ['一、左列留空'], ['试验内容'], HEADER,
            [1, None, '与', '液压正常'], [2, None, None, '风压正常'],
            [3, '端位到位'], ['试验恢复'],
        ]
        result = excel_results(rows, ('C4:C5',))['auto']
        items = logic_items(result)
        self.assertEqual(len(items), 2, items)
        group, outside = items
        self.assertEqual(group['source'], 'C4:C5')
        self.assertEqual(group['operator'], '且')
        self.assertEqual([c['text'] for c in group['children']], ['液压正常', '风压正常'])
        self.assertEqual(outside['text'], '端位到位')

    def test_mixed_and_unknown_numbering_does_not_drop_later_known_rows(self):
        result = excel_results([
            ['一、混合序号'], ['试验内容'], HEADER,
            [1, '标准数字项'], ['1.1', '点分数字项'], ['Q-?', '序号不明的原条件'],
            [2, '后续明确条件甲'], [3, '后续明确条件乙'],
            ['试验恢复'], [4, '不转换恢复段'],
        ])['auto']
        text = condition_texts(result)
        known = ['标准数字项', '点分数字项', '后续明确条件甲', '后续明确条件乙']
        self.assertTrue(all(x in text for x in known), text)
        self.assertEqual([text.index(x) for x in known], sorted(text.index(x) for x in known))
        self.assertNotIn('不转换恢复段', text)
        self.assertTrue(any(w['source'] == 'A6' and '序号' in w['message']
                            for w in result['warnings']), result['warnings'])

    def test_uncached_formula_does_not_become_a_plain_condition(self):
        # openpyxl saves formula expressions but cannot generate cached results.
        result = excel_results([
            ['一、无缓存公式'], ['试验内容'], HEADER,
            [1, '=IF(1=1,"无缓存条件","其他条件")'],
            [2, '可确认的后续条件', None, None, '=2+3'], ['试验恢复'],
        ])['auto']
        self.assertEqual([node['text'] for node in logic_items(result)], ['可确认的后续条件'])
        self.assertNotIn('IF(', condition_texts(result))
        self.assertNotIn('无缓存条件', condition_texts(result))
        self.assertTrue(any(w['source'] == 'B4' and '公式' in w['message'] for w in result['warnings']),
                        result['warnings'])
        self.assertTrue(any(w['source'] == 'E5' and '公式' in w['message'] for w in result['warnings']))
        self.assertFalse(annotations(logic_items(result)[0]))

    def test_valid_formula_cache_is_used_and_error_cache_is_reported(self):
        workbook = Workbook()
        for row in (['一、公式缓存'], ['试验内容'], HEADER,
                    [1, '有效缓存条件', None, None, '=2+3'],
                    [2, '错误缓存条件', None, None, '=1/0']):
            workbook.active.append(row)
        raw, patched = BytesIO(), BytesIO()
        workbook.save(raw)
        workbook.close()
        with ZipFile(raw) as original, ZipFile(patched, 'w') as updated:
            for name in original.namelist():
                payload = original.read(name)
                if name == 'xl/worksheets/sheet1.xml':
                    payload = payload.replace(b'<f>2+3</f><v></v>', b'<f>2+3</f><v>5</v>')
                    payload = payload.replace(b'<c r="E5"><f>1/0</f><v></v></c>',
                                              b'<c r="E5" t="e"><f>1/0</f><v>#DIV/0!</v></c>')
                updated.writestr(name, payload)
        names, inputs = read_workbook(patched)
        result = convert_rows(inputs[names[0]])
        self.assertEqual(annotations(logic_items(result)[0]), [{'kind': 'setpoint', 'text': '5', 'source': 'E4'}])
        self.assertFalse(annotations(logic_items(result)[1]))
        self.assertNotIn('#DIV/0!', result['markdown'])
        self.assertTrue(any(w['source'] == 'E5' and '错误值' in w['message'] for w in result['warnings']))

    def test_malformed_second_header_cannot_reuse_previous_table_columns(self):
        result = excel_results([
            ['一、表头边界'], ['试验内容'], HEADER,
            [1, '第一表条件'], ['序号', '误写的表头'], [1, '无法确认列的条件'],
            ['编号', '逻辑条件', None, None, '定值'], [1, '可恢复的后续条件', None, None, '8 kPa'],
        ])['auto']
        self.assertEqual([node['text'] for node in logic_items(result)], ['第一表条件', '可恢复的后续条件'])
        self.assertEqual(annotations(logic_items(result)[1]), [{'kind': 'setpoint', 'text': '8 kPa', 'source': 'E8'}])
        self.assertTrue(any(w['source'] == 'A5' and '表头' in w['message'] for w in result['warnings']))

    def test_formal_word_round_trip_preserves_text_and_native_numbering(self):
        rows = [
            ['一、正式导出'], ['试验内容'], ['1.保护逻辑（或）'], HEADER,
            [1, 'R优先', '复位请求', None, None, '确认占位A', '备注占位A'], [2, None, '置位请求'],
            [3, '或取反', '原始输入甲', None, None, '确认占位B', '备注占位B'], [4, None, '原始输入乙'],
            [5, '或，延时5s', '第一超温输入'], [6, None, '第二超温输入'], [7, None, '第三超温输入'],
            [8, '保险压力告警', '取反', '2s', '7.6 kPa', '确认占位C', '备注占位C'], ['试验恢复'],
        ]
        result = excel_results(rows, ('B5:B6', 'B7:B8', 'B9:B11'))['auto']
        r_priority, unresolved, _, _ = logic_items(result)
        self.assertEqual(r_priority['semanticType'], 'special')
        self.assertFalse(r_priority['needsReview'])
        self.assertEqual([c['text'] for c in r_priority['children']], ['复位请求', '置位请求'])
        self.assertEqual(unresolved['semanticType'], 'unknown')
        self.assertTrue(unresolved['needsReview'])
        self.assertEqual([c['text'] for c in unresolved['children']], ['原始输入甲', '原始输入乙'])
        self.assertFalse(any(a['kind'] == 'negation' for node in walk([unresolved]) for a in annotations(node)))
        with BytesIO() as stream:
            create_formal_document([result], {}, title='正式导出', source_name='样例.xlsx').save(stream)
            stream.seek(0)
            copy = Document(stream)
        paragraphs = [p for p in copy.paragraphs if p.style.name == 'Logic Condition']
        text = '\n'.join(p.text for p in paragraphs)
        for value in ('R优先', '或取反', '复位请求', '置位请求', '原始输入甲', '原始输入乙',
                      '第一超温输入', '第二超温输入', '第三超温输入', '保险压力告警', '2s', '7.6 kPa'):
            self.assertIn(value, text)
        self.assertEqual(text.count('延时5s'), 1, text)
        self.assertTrue(any('保险压力告警' in p.text and '取反' in p.text and '2s' in p.text and '7.6 kPa' in p.text
                            for p in paragraphs), text)
        for excluded in ('确认占位', '备注占位'):
            self.assertNotIn(excluded, result['markdown'])
            self.assertNotIn(excluded, copy._element.xml)
        self.assertTrue(any(p.text == '1.保护逻辑（或）' and p.style.name == 'Heading 3' for p in copy.paragraphs))
        native_ids = {int(n.get(qn('w:numId'))) for n in copy.part.numbering_part.element.findall(qn('w:num'))}
        layout = [line for line in result['layout'] if line['kind'] == 'item']
        self.assertEqual(len(paragraphs), len(layout))
        for paragraph, line in zip(paragraphs, layout):
            number = paragraph._p.pPr.numPr
            self.assertIsNotNone(number, paragraph.text)
            self.assertIn(number.numId.val, native_ids)
            self.assertEqual(number.ilvl.val, line['depth'])
        self.assertGreater(max(p._p.pPr.numPr.ilvl.val for p in paragraphs), 0)


if __name__ == '__main__':
    unittest.main()
