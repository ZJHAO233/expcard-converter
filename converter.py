"""Python conversion core for the offline web edition.

The parser follows the existing Python prototype's Excel conventions and keeps
the conversion logic independent from the web server so it can also be used by
CLI or a future desktop wrapper.
"""
from __future__ import annotations

import copy
import json
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from pathlib import Path
from typing import Any, BinaryIO

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from logic_model import Block, Rules, classify_tree
from document_layout import plan_document, layout_to_markdown
from word_style import create_engineering_document


_DURATION = r"(?:\d+(?:\.\d+)?|\.\d+)\s*(?:毫秒|秒钟|秒|分钟|分|小时|ms|min|s|h)"
_MODIFIER = re.compile(rf"(?:(延时|延迟|脉冲)\s*[:：]?\s*{_DURATION}|{_DURATION}\s*(延时|延迟|脉冲)|{_DURATION})", re.I)
_FORMAT_LITERAL = r'(?:"[^"\r\n]*"|\\[^\r\n]| )'
_NUMBER_DISPLAY = re.compile(
    rf'(?P<prefix>{_FORMAT_LITERAL}*)(?P<whole>#,##0|#*0+)(?:\.(?P<fraction>0*#{{0,12}}))?'
    rf'(?P<percent>%?)(?P<suffix>{_FORMAT_LITERAL}*)'
)
_FORMAT_TOKEN = re.compile(r'"([^"\r\n]*)"|\\([^\r\n])|( )')
_LEGACY_CONDITION_HEADERS = {"逻辑", "内容", "信号名称"}
_CONFIRMATION_MARK = re.compile(r"(?:[是否]\s*[□☐☑☒√✓×]|[□☐☑☒√✓×]\s*[是否]?)(?:\s*(?:[、/／]\s*)?(?:[是否]\s*)?[□☐☑☒√✓×])*")


def modifier_kind(value: str) -> str:
    if value in {"取反", "取非"}:
        return "negation"
    match = _MODIFIER.fullmatch(value)
    if match:
        label = match[1] or match[2]
        return {"延时": "delay", "延迟": "delay", "脉冲": "pulse"}.get(label, "timing")
    return ""


def text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _format_setpoint(value: str, number_format: str) -> str | None:
    """Render a conservative subset of Excel numeric masks; never guess others."""
    match = _NUMBER_DISPLAY.fullmatch(number_format)
    if not match:
        return None
    whole, fraction, percent = match['whole'], match['fraction'] or '', match['percent']
    if (match['fraction'] == '' or len(whole) > 15 or len(fraction) > 12):
        return None
    try:
        number = Decimal(value)
        if not number.is_finite():
            return None
        with localcontext() as ctx:
            ctx.prec = max(28, number.adjusted() + len(fraction) + 6, len(number.as_tuple().digits) + 2)
            scaled = number.copy_abs().scaleb(2) if percent else number.copy_abs()
            rounded = scaled.quantize(Decimal(1).scaleb(-len(fraction)), rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return None
    integer, _, decimal = format(rounded, 'f').partition('.')
    mandatory = fraction.count('0')
    decimal = decimal.rstrip('0').ljust(mandatory, '0')
    integer = format(int(integer), ',') if ',' in whole else integer.zfill(whole.count('0'))

    def literal(part):
        return ''.join(next(group for group in token.groups() if group is not None)
                       for token in _FORMAT_TOKEN.finditer(part))

    return ('-' if number < 0 and rounded else '') + literal(match['prefix']) + integer + (
        '.' + decimal if decimal else '') + percent + literal(match['suffix'])


def first_content(row: list[str], rules: Rules, start: int = 0) -> str:
    for value in row[start:]:
        if value and not rules.is_logic(value):
            return value
    return ""


class SheetRows(list):
    """Worksheet values with the original, 0-based merge boundaries intact."""

    def __init__(self, rows, merges, formula_issues=(), number_formats=None):
        super().__init__(rows)
        self.merges = merges
        self.formula_issues = formula_issues
        self.number_formats = number_formats or {}


class ExpCardParser:
    def __init__(self, rows: list[list[Any]], rules: Rules | None = None):
        self.rules = rules or Rules.load()
        self.table = self.rules.table
        self.skip_sections = set(self.table["skipSections"])
        self.content_section = self.table["contentSection"]
        self.precondition_section = self.table["preconditionSection"]
        self.header = self.table["header"]
        self.header_names = {self.header, *self.table.get("headerAliases", [])}
        self.condition_names = {self.table["conditionColumn"], *self.table.get("conditionColumnAliases", [])}
        self.annotation_labels = self.table.get("annotationColumns", {"定值": "setpoint"})
        self.rows = [[text(v) for v in row] for row in rows]
        self.merges = getattr(rows, "merges", None)
        self.number_formats = getattr(rows, "number_formats", {})
        self.display_values: dict[tuple[int, int], str] = {}
        self.blocks: list[Block] = []
        self.in_content = False
        self.skip = False
        self.special_positions: list[list[int]] = []
        self.warnings: list[dict[str, str]] = [
            {"source": self._coordinate(row, col), "message": message}
            for row, col, message in getattr(rows, "formula_issues", ())
        ]
        self.condition_ranges: list[dict[str, int]] = []

    def _matches(self, name: str, value: str) -> bool:
        return any(re.search(pattern, value) for pattern in self.table[name])

    def _is_title(self, value: str) -> bool:
        return self._matches("titlePatterns", value)

    def _is_subtitle(self, value: str) -> bool:
        return self._matches("subtitlePatterns", value) and not self._is_subitem(value)

    def _is_subitem(self, value: str) -> bool:
        return self._matches("subitemPatterns", value)

    def _is_number(self, value: str) -> bool:
        return self._matches("numberPatterns", value)

    def parse(self) -> list[Block]:
        if self.merges is None and any(self._signal_column(row, self._condition_columns(row)) is not None for row in self.rows):
            self.merges = {}
        if self.merges is not None and any(self._condition_columns(row) for row in self.rows):
            blocks = self._parse_tables()
        else:
            blocks = self._parse_flat_rows()
        classify_tree(blocks, self.rules, inplace=True)
        # A semantic review flag must also be visible in the warning list.
        def add_reviews(nodes):
            for node in nodes:
                if node.needs_review and not any(w["source"] == node.source for w in self.warnings):
                    self._warn(node.source, f"“{node.logic or node.text}”的逻辑含义待确认，保留原文及结构。")
                add_reviews(node.children or [])
        add_reviews(blocks)
        return blocks

    def _parse_flat_rows(self) -> list[Block]:
        index = 0
        has_content_marker = any(self._value(i, 0) == self.content_section for i in range(len(self.rows)))
        # Keep the old compact JSON input usable, but never treat trailing
        # Excel columns as operands solely because a condition is blank.
        columns: set[int] | None = None
        unknown: set[int] = set()
        card_columns = False
        while index < len(self.rows):
            row = self.rows[index]
            a = row[0] if row else ""
            b = row[1] if len(row) > 1 else ""
            if not a and not b:
                index += 1
                continue
            if a in self.header_names:
                explicit = self._condition_columns(row)
                if explicit:
                    columns, unknown = set(range(*explicit)), set()
                else:
                    columns, unknown = self._legacy_columns(index, row)
                    message = ("未识别标准条件表头，仅使用已识别的旧式逻辑列；请复核分组与定值。" if columns else
                               "未识别标准条件表头且无法确认条件列，本段只保留原表，不写入正文。")
                    self._warn(self._coordinate(index, 0), message)
                card_columns = self.in_content or not has_content_marker
                index += 1
                continue
            if a in self.table["headerSkipLabels"]:
                index += 1
                continue
            if self._is_title(a):
                if card_columns:
                    columns, unknown, card_columns = None, set(), False
                self.blocks.append(Block("title", a, source=self._coordinate(index, 0)))
                self.in_content, self.skip = False, False
                index += 1
                continue
            if a in self.skip_sections:
                self.skip = True
                self.in_content = False
                if card_columns:
                    columns, unknown, card_columns = None, set(), False
                index += 1
                continue
            if a == self.content_section:
                self.in_content, self.skip = True, False
                index += 1
                continue
            if self.skip or (has_content_marker and not self.in_content):
                index += 1
                continue
            if self._is_subtitle(a):
                self.blocks.append(Block("subtitle", self._normalize_title(a), 1, self._title_logic(a), source=self._coordinate(index, 0)))
                index += 1
                continue
            if self._is_number(a):
                block, end = self._parse_number(index, columns)
                if block.text or block.children:
                    self.blocks.append(block)
                for r in range(index, end):
                    unclassified = unknown if columns is not None else (
                        range(4, len(self.rows[r])) if self.merges is not None else ())
                    for col in sorted(unclassified):
                        value = self._value(r, col)
                        if value and (columns is not None or not _CONFIRMATION_MARK.fullmatch(value)):
                            self._warn(self._coordinate(r, col), "无法确认该列用途，保留在原表，未写入正文。")
                index = end
                continue
            index += 1
        return self.blocks

    def _legacy_columns(self, index: int, row: list[str]) -> tuple[set[int], set[int]]:
        ignored = {*self.table['stopColumns'], *self.annotation_labels, '试验确认', '验证结果', '说明'}
        limit = next((c for c, label in enumerate(row[1:], 1) if label in ignored), len(row))
        columns = set()
        for c in range(1, limit):
            if row[c] in _LEGACY_CONDITION_HEADERS:
                _, right = (self.merges or {}).get((index, c), (index, c))
                columns.update(range(c, min(limit, right + 1)))
        return columns, set(range(1, limit)) - columns

    def _condition_columns(self, row: list[str]) -> tuple[int, int] | None:
        if not row or row[0] not in self.header_names:
            return None
        start = next((i for i, value in enumerate(row[1:], 1) if value in self.condition_names), None)
        if start is None:
            return None
        end = next((i for i in range(start + 1, len(row))
                    if row[i] in self.table["stopColumns"]), len(row))
        return (start, end) if start < end else None

    @staticmethod
    def _signal_column(row: list[str], columns: tuple[int, int] | None) -> int | None:
        if columns is None:
            return None
        matches = [c for c in range(*columns) if row[c] == "信号名称"]
        return matches[0] if len(matches) == 1 else None

    def _value(self, row: int, column: int) -> str:
        return self.rows[row][column] if column < len(self.rows[row]) else ""

    @staticmethod
    def _coordinate(row: int, column: int) -> str:
        return f"{get_column_letter(column + 1)}{row + 1}"

    def _warn(self, source: str, message: str):
        self.warnings.append({"source": source, "message": message})

    def _parse_tables(self) -> list[Block]:
        """Use header-defined columns and merges, never a guessed row-number span."""
        cursor = 0
        has_content_marker = any(self._value(i, 0) == self.content_section for i in range(len(self.rows)))
        active = not has_content_marker
        # A card may have one header shared by several numbered subtitles.
        # Inherit it only inside the same active test-content section.
        columns: tuple[int, int] | None = None
        signal_column = None
        annotation_columns: dict[int, str] = {}
        uncovered: list[int] = []

        def report_uncovered():
            if not uncovered:
                return
            first = self._coordinate(uncovered[0], 0)
            last = self._coordinate(uncovered[-1], 0)
            self._warn(first if first == last else f"{first}:{last}", "未识别试验条件行的序号或条件表头，未将这些行写入正文；请对照原表核对。")
            uncovered.clear()

        while cursor < len(self.rows):
            a = self._value(cursor, 0)
            if self._is_title(a):
                report_uncovered()
                source = self._coordinate(cursor, 0)
                # Identically named chapters are independent source sections.
                # Preserve each occurrence without treating it as a warning.
                self.blocks.append(Block("title", a, source=source))
                active = not has_content_marker
                columns = None
                signal_column = None
                annotation_columns = {}
            elif a == self.content_section:
                report_uncovered()
                active = True
                columns = None
                signal_column = None
                annotation_columns = {}
            elif a in self.skip_sections:
                report_uncovered()
                if a == self.precondition_section and not any(block.kind == "title" for block in self.blocks):
                    # A single-card sheet often has a plain title immediately
                    # above this section instead of a Chinese numbered title.
                    prev = cursor - 1
                    while prev >= 0 and not self._value(prev, 0):
                        prev -= 1
                    if prev >= 0 and self._value(prev, 0) not in self.skip_sections:
                        self.blocks.append(Block("title", self._value(prev, 0), source=self._coordinate(prev, 0)))
                active = False
                columns = None
                signal_column = None
                annotation_columns = {}
            elif active and self._is_subtitle(a):
                report_uncovered()
                self.blocks.append(Block("subtitle", self._normalize_title(a), 1, self._title_logic(a), source=self._coordinate(cursor, 0)))
            elif active:
                explicit = self._condition_columns(self.rows[cursor])
                if explicit:
                    report_uncovered()
                    columns = explicit
                    signal_column = self._signal_column(self.rows[cursor], columns)
                    annotation_columns = {i: self.annotation_labels[value]
                                          for i, value in enumerate(self.rows[cursor]) if value in self.annotation_labels}
                    start = cursor + 1
                elif a in self.header_names:
                    report_uncovered()
                    self._warn(self._coordinate(cursor, 0), "未识别条件表头；后续行不会沿用上一张表的列范围。")
                    columns, signal_column, annotation_columns = None, None, {}
                    cursor += 1
                    continue
                elif columns and (self._is_number(a) or self._is_subitem(a)
                                   or (not a and any(self._value(cursor, c) for c in range(*columns)))):
                    report_uncovered()
                    start = cursor
                else:
                    # One bad row must not discard known columns for later numbered rows.
                    if (columns and (any(self._value(cursor, c) for c in range(*columns))
                                     or any(self._value(cursor, c) for c in annotation_columns))) or (
                            not columns and (self._is_number(a) or self._is_subitem(a)) and any(self.rows[cursor][1:])):
                        if uncovered and cursor > uncovered[-1] + 1:
                            report_uncovered()
                        uncovered.append(cursor)
                    cursor += 1
                    continue
                first, last = columns
                end = start
                while end < len(self.rows):
                    heading = self._value(end, 0)
                    if (heading in self.skip_sections or heading == self.content_section or heading in self.header_names
                            or self._is_title(heading) or self._is_subtitle(heading)):
                        break
                    # Any nonnumber text in A starts a different row type.
                    if heading and not (self._is_number(heading) or self._is_subitem(heading)):
                        break
                    end += 1
                blocks = self._parse_condition_range(start, end, first, last, signal_column=signal_column)
                if signal_column is not None:
                    self._attach_signal_names(blocks, signal_column, first, last, start, end)
                self._attach_annotations(blocks, annotation_columns, start, end)
                self.blocks.extend(blocks)
                self.condition_ranges.append({"startRow": cursor + 1, "endRow": end,
                                              "startCol": first + 1, "endCol": last})
                # Empty numbered rows contribute no condition. The recursion
                # above already skips them without reading confirmation cells.
                cursor = end
                continue
            cursor += 1
        report_uncovered()
        return self.blocks

    def _attach_signal_names(self, blocks: list[Block], signal_column: int,
                             first: int, last: int, start: int, end: int) -> None:
        # Preserve the existing merge-aware parse as fallback. Only replace
        # a proven description -> signal edge, before semantic classification.
        def is_group(value: str) -> bool:
            return (self.rules.is_logic(value)
                    or any(re.search(p, value) for p in self.rules.special_r)
                    or any(re.search(entry['pattern'], value) for entry in self.rules.named_groups)
                    or any(re.fullmatch(p, value) for p in self.rules.raw.get('embeddedExpressions', [])))

        collapsed = set()

        def visit(node: Block, ancestors: tuple[Block, ...] = ()) -> None:
            children = node.children or []
            if len(children) == 1 and node.logic and not is_group(node.logic):
                child = children[0]
                c0, r0, c1, r1 = range_boundaries(node.source)
                sc0, sr0, sc1, sr1 = range_boundaries(child.source)
                if (c0 <= c1 < sc0 == signal_column + 1 and sc1 <= last
                        and start < r0 == r1 == sr0 == sr1 <= end
                        and child.text and not child.children and not child.logic):
                    row, col = r0 - 1, c0 - 1
                    # Exclude clipped vertical/horizontal merges and any other
                    # same-row descriptions not accounted for by known groups.
                    parent_merge = self.merges.get((row, col), (row, col))
                    child_merge = self.merges.get((row, signal_column), (row, signal_column))
                    if parent_merge == (row, c1 - 1) and child_merge == (row, sc1 - 1):
                        groups = {range_boundaries(g.source)[:2] for g in ancestors if is_group(g.logic)}
                        if all(c in (col, signal_column) or not self._value(row, c) or (c + 1, r0) in groups
                               for c in range(first, last)):
                            node.text, node.logic, node.children = node.logic, "", None
                            node.metadata = {"signalName": child.text, "signalSource": child.source}
                            collapsed.add(node.source)
                            return
            for child in children:
                visit(child, (*ancestors, node))

        for block in blocks:
            visit(block)
        if collapsed:
            self.warnings = [w for w in self.warnings if not (
                w['source'] in collapsed and w['message'] == '同一行存在多级条件，但无纵向合并；保留原层级。')]

    def _attach_annotations(self, blocks: list[Block], columns: dict[int, str], start: int, end: int) -> None:
        if not columns:
            return
        by_rows: dict[tuple[int, int], list[Block]] = {}
        leaves_by_row: dict[int, list[Block]] = {}
        ambiguous_rows: set[int] = set()

        def index(nodes):
            for node in nodes:
                left, top, right, bottom = range_boundaries(node.source)
                intact = self.merges.get((top - 1, left - 1), (top - 1, left - 1)) == (bottom - 1, right - 1)
                if intact:
                    by_rows.setdefault((top - 1, bottom - 1), []).append(node)
                if node.children:
                    if top == bottom and not self.rules.is_logic(node.logic):
                        # Two same-row descriptions were retained structurally, not
                        # proven to be a label/operand pair. Do not pick the deepest one.
                        ambiguous_rows.add(top - 1)
                    index(node.children)
                elif intact and node.text and not (self.rules.is_logic(node.text) or modifier_kind(node.text)):
                    for row in range(top - 1, bottom):
                        leaves_by_row.setdefault(row, []).append(node)

        index(blocks)
        for row in range(start, end):
            for col, kind in columns.items():
                value = self._value(row, col)
                if not value:
                    continue
                bottom, right = self.merges.get((row, col), (row, col))
                source = self._range_source(row, col, bottom, right)
                if kind == 'setpoint' and (num_format := self.number_formats.get((row, col))):
                    displayed = _format_setpoint(value, num_format)
                    if displayed is None:
                        self._warn(source, f"定值单元格的 Excel 显示格式“{num_format}”暂不支持；保留底层值“{value}”供复核，未写入正文。")
                        continue
                    self.display_values[row, col] = value = displayed
                candidates: list[Block] = []
                if right == col and bottom < end:
                    if bottom == row:
                        if row not in ambiguous_rows:
                            candidates = leaves_by_row.get(row, [])
                    else:
                        candidates = by_rows.get((row, bottom), [])
                if len(candidates) == 1:
                    self._add_annotation(candidates[0], kind, value, source)
                else:
                    self._warn(source, f"“{value}”的定值或限定范围未能唯一对应到条件/分组，保留在原表并需复核。")

    @staticmethod
    def _add_annotation(node: Block, kind: str, value: str, source: str) -> None:
        if node.metadata is None:
            node.metadata = {}
        node.metadata.setdefault("annotations", []).append({"kind": kind, "text": value, "source": source})

    def _range_source(self, row: int, col: int, bottom: int, right: int) -> str:
        start = self._coordinate(row, col)
        return start if (row, col) == (bottom, right) else f"{start}:{self._coordinate(bottom, right)}"

    def _read_postfix(self, row: int, first: int, limit: int, signal_column: int | None):
        """Recognize only a standalone suffix run after a single condition cell."""
        modifiers = []
        signal = None
        for col in range(first, limit):
            value = self._value(row, col)
            if not value:
                continue
            bottom, right = self.merges.get((row, col), (row, col))
            if bottom != row or right >= limit or (col != signal_column and signal_column is not None and col < signal_column <= right):
                return [], None
            source = self._range_source(row, col, row, right)
            if col == signal_column:
                signal = (value, source)
            elif kind := modifier_kind(value):
                modifiers.append((kind, value, source))
            else:
                return [], None
        return modifiers, signal

    def _parse_condition_range(self, start: int, end: int, column: int, limit: int,
                               *, signal_column: int | None = None) -> list[Block]:
        if column >= limit:
            return []
        blocks: list[Block] = []
        r = start
        while r < end:
            value = self._value(r, column)
            source = self._coordinate(r, column)
            if not value:
                # Search the entire contiguous blank interval, not just this row:
                # a merged child to the right still owns its following rows.
                blank_end = r + 1
                while blank_end < end and not self._value(blank_end, column):
                    blank_end += 1
                if any(self._value(rr, c) for rr in range(r, blank_end) for c in range(column + 1, limit)):
                    self._warn(source, "条件列存在空缺，保留右侧实际内容。")
                    blocks.extend(self._parse_condition_range(r, blank_end, column + 1, limit,
                                                              signal_column=signal_column))
                r = blank_end
                continue
            bottom, right = self.merges.get((r, column), (r, column))
            if bottom >= end or right >= limit:
                self._warn(source, "合并区超出当前条件组边界，已限制在本组内。")
            bottom = min(bottom, end - 1)
            next_col = min(right + 1, limit)
            source = self._range_source(r, column, bottom, min(right, limit - 1))
            modifiers, signal = [], None
            if (bottom == r and column != signal_column and next_col < limit
                    and not self.rules.is_logic(value) and not modifier_kind(value)
                    and not any(re.search(pattern, value) for pattern in self.rules.special_r)
                    and not any(re.search(entry["pattern"], value) for entry in self.rules.named_groups)
                    and not any(re.fullmatch(pattern, value) for pattern in self.rules.raw.get("embeddedExpressions", []))):
                modifiers, signal = self._read_postfix(r, next_col, limit, signal_column)
            if modifiers:
                node = Block("item", value, 2, source=source)
                if signal:
                    node.metadata = {"signalName": signal[0], "signalSource": signal[1]}
                for kind, annotation, location in modifiers:
                    self._add_annotation(node, kind, annotation, location)
                blocks.append(node)
            elif bottom > r or any(self._value(r, c) for c in range(next_col, limit)):
                children = self._parse_condition_range(r, bottom + 1, next_col, limit, signal_column=signal_column)
                if children:
                    if bottom == r:
                        self._warn(source, "同一行存在多级条件，但无纵向合并；保留原层级。")
                    blocks.append(Block("item", "", 2, value, children, source))
                else:
                    self._warn(source, "纵向合并条件没有子项，保留原文。")
                    blocks.append(Block("item", value, 2, source=source))
            else:
                blocks.append(Block("item", value, 2, source=source))
            r = bottom + 1
        return blocks

    def _parse_number(self, index: int, columns: set[int] | None = None) -> tuple[Block, int]:
        def filtered(row: list[str]) -> list[str]:
            return [value if c == 0 or ((c in columns if columns is not None else
                                       self.merges is None or c < 4) and not _CONFIRMATION_MARK.fullmatch(value))
                    else '' for c, value in enumerate(row)]

        row = filtered(self.rows[index])
        sequence, b = row[0], row[1] if len(row) > 1 else ""
        if self.rules.is_qualified_logic(b):
            # A/B may be vertically merged. The first operand is on the
            # numbered row itself, followed by rows with blank A and B.
            # Only C/D contain operands; E-G are setpoint/check/remark columns.
            children: list[Block] = []
            cursor = index
            while cursor < len(self.rows):
                current = filtered(self.rows[cursor])
                if cursor != index and any(current[:2]):
                    break
                content = first_content(current[2:4], self.rules)
                if not content:
                    break
                children.append(Block("item", content, 2, source=self._coordinate(cursor, 2 + current[2:4].index(content))))
                cursor += 1
            if children:
                return Block("item", "", 2, b, children, self._coordinate(index, 1)), cursor
        direct = first_content(row, self.rules, 1)
        children: list[Block] = []
        cursor = index + 1
        while cursor < len(self.rows):
            current = filtered(self.rows[cursor])
            a = current[0] if current else ""
            if a and not (self._is_subitem(a) and a.startswith(sequence + ".")):
                break
            values = current[1:] if columns is not None else current[1:5]
            content = first_content(values, self.rules)
            if content:
                connector = values[0] if values and self.rules.is_logic(values[0]) else ""
                children.append(Block("item", content, 2, connector, source=self._coordinate(cursor, 1 + values.index(content))))
            cursor += 1
        connector = b if b and self.rules.is_logic(b) else ""
        source = self._coordinate(index, 1 + row[1:].index(direct)) if direct else self._coordinate(index, 0)
        if children:
            return Block("item", direct, 2, connector, children, source), cursor
        return Block("item", direct, 2, connector, source=source), cursor

    @staticmethod
    def _normalize_title(value: str) -> str:
        return value.replace("(", "（").replace(")", "）")

    def _title_logic(self, value: str) -> str:
        body = re.sub(r"^\d+\.\s*", "", value).strip()
        if self.rules.is_logic(body):
            return body
        labels = [match.group(1) for match in re.finditer(r"[（(]\s*([^（）()]+?)\s*[）)]", value)
                  if self.rules.is_logic(match.group(1))]
        if len(set(labels)) == 1:
            return labels[0]
        return ""


def layout_options(rules: Rules, mode: str | None = None) -> dict[str, Any]:
    options = dict(rules.output)
    if mode is not None:
        if mode not in {"auto", "inline", "hierarchy"}:
            raise ValueError("layoutMode 必须为 auto、inline 或 hierarchy")
        options["mode"] = mode
    return options


def blocks_to_markdown(blocks: list[Block], options: dict[str, Any] | None = None) -> str:
    return layout_to_markdown(plan_document(blocks, options))


def set_run_font(run, name: str = "宋体", size: int = 10):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)


def clone_paragraph_format(source, target):
    if source._p.pPr is not None:
        target._p.insert(0, copy.deepcopy(source._p.pPr))


def add_content_after(paragraph, markdown: str):
    lines = markdown.splitlines() or [""]
    anchor = paragraph
    for line in lines:
        new_p = OxmlElement("w:p")
        anchor._p.addnext(new_p)
        from docx.text.paragraph import Paragraph
        current = Paragraph(new_p, anchor._parent)
        clone_paragraph_format(paragraph, current)
        run = current.add_run(line)
        set_run_font(run)
        anchor = current
    paragraph._element.getparent().remove(paragraph._element)


def replace_inline(container, mapping: dict[str, str]):
    for paragraph in getattr(container, "paragraphs", []):
        full = "".join(run.text or "" for run in paragraph.runs)
        if "{{CONTENT}}" in full:
            add_content_after(paragraph, mapping.get("CONTENT", ""))
            continue
        changed = full
        for key, value in mapping.items():
            changed = changed.replace("{{" + key + "}}", value)
        if changed != full:
            if paragraph.runs:
                paragraph.runs[0].text = changed
                for run in paragraph.runs[1:]:
                    run.text = ""
            else:
                paragraph.add_run(changed)
    for table in getattr(container, "tables", []):
        for row in table.rows:
            for cell in row.cells:
                replace_inline(cell, mapping)


def make_document(template: Path | None, output: Path | BinaryIO, mapping: dict[str, str],
                  blocks: list[Block], options: dict[str, Any] | None = None):
    # Build the Word document directly from parsed Excel blocks.  Markdown is
    # not involved in this path; a template is used only as a style container.
    if not template or not template.exists():
        doc = create_engineering_document(mapping.get("TITLE") or "试验卡转换结果",
                                          plan_document(blocks, options))
        if isinstance(output, Path):
            output.parent.mkdir(parents=True, exist_ok=True)
        doc.save(output)
        return
    doc = Document(str(template)) if template and template.exists() else Document()
    # Keep the template's styles/section settings, but remove sample body text.
    body = doc._element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)
    # Some supplied templates refer to styles without defining them. Supply
    # missing paragraph styles rather than failing or discarding the template.
    for name, size, bold in [("Normal", 12, False), ("Heading 1", 18, True),
                             ("Heading 2", 16, True), ("Heading 3", 14, True)]:
        try:
            doc.styles[name]
        except KeyError:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            style.font.name = "宋体"
            style.font.size = Pt(size)
            style.font.bold = bold
            style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")
            if name.startswith("Heading "):
                outline = OxmlElement("w:outlineLvl")
                outline.set(qn("w:val"), str(int(name[-1]) - 1))
                style._element.get_or_add_pPr().append(outline)
    title = doc.add_heading(mapping.get("TITLE") or "试验卡转换结果", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for line in plan_document(blocks, options):
        if line.kind in {"title", "sheet"}:
            doc.add_heading(line.text, level=2)
        elif line.kind == "subtitle":
            doc.add_heading(line.text, level=3)
        elif line.kind == "item":
            paragraph = doc.add_paragraph(style="Normal")
            # Actual paragraph indentation, independent of Markdown syntax.
            paragraph.paragraph_format.left_indent = Pt(18 * line.depth)
            paragraph.add_run(f"{line.marker} {line.text}".strip())
    if isinstance(output, Path):
        output.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output))
    else:
        doc.save(output)


def read_workbook(excel: Path | BinaryIO) -> tuple[list[str], dict[str, SheetRows]]:
    # openpyxl read_only mode does not expose merged_cells. Load without
    # saving the source file so the structural grouping can be preserved.
    workbook = load_workbook(excel, data_only=True)
    try:
        names = list(workbook.sheetnames)
        rows = {}
        if not isinstance(excel, Path):
            excel.seek(0)
        # Cached values and the presence of a formula are separate views in
        # openpyxl. Never parse the formula text or evaluate it ourselves.
        with_formula = load_workbook(excel, data_only=False, read_only=True)
        try:
            for name in names:
                sheet = workbook[name]
                if not hasattr(sheet, "merged_cells"):
                    continue  # A chart sheet is not an Excel table.
                merges = {(m.min_row - 1, m.min_col - 1): (m.max_row - 1, m.max_col - 1)
                          for m in sheet.merged_cells.ranges}
                values, formats = [], {}
                for r, row in enumerate(sheet.iter_rows()):
                    values.append([cell.value for cell in row])
                    for c, cell in enumerate(row):
                        if cell.value is not None and cell.data_type in {'n', 'd'} and cell.number_format != 'General':
                            formats[r, c] = cell.number_format
                issues = []
                formulas = with_formula[name]
                formulas.reset_dimensions()
                for row in formulas.iter_rows():
                    for cell in row:
                        if cell.data_type != "f":
                            continue
                        cached = sheet.cell(cell.row, cell.column)
                        if cached.value is None or cached.data_type == "e":
                            message = ("公式没有可用的缓存值，未写入正文。请用 Excel 重算并保存后再转换。"
                                       if cached.value is None else
                                       "公式缓存是错误值，未写入正文。请在 Excel 更正公式并保存后再转换。")
                            values[cell.row - 1][cell.column - 1] = None
                            issues.append((cell.row - 1, cell.column - 1, message))
                rows[name] = SheetRows(values, merges, issues, formats)
        finally:
            with_formula.close()
        return list(rows), rows
    finally:
        workbook.close()


def convert_rows(rows: list[list[Any]], sheet: str = "Sheet1", *, rules: Rules | None = None,
                 layout_mode: str | None = None) -> dict[str, Any]:
    rules = rules or Rules.load()
    parser = ExpCardParser(rows, rules)
    blocks = parser.parse()
    options = layout_options(rules, layout_mode)
    layout = plan_document(blocks, options)
    for (row, col), displayed in parser.display_values.items():
        parser.rows[row][col] = displayed
    merges = [{"range": f"{parser._coordinate(r0, c0)}:{parser._coordinate(r1, c1)}",
               "startRow": r0 + 1, "endRow": r1 + 1, "startCol": c0 + 1, "endCol": c1 + 1}
              for (r0, c0), (r1, c1) in sorted((parser.merges or {}).items())]
    return {"sheetName": sheet, "markdown": layout_to_markdown(layout),
            "layout": [line.to_dict() for line in layout], "layoutMode": options.get("mode", "auto"),
            "blocks": [block.to_dict() for block in blocks], "sourceRows": parser.rows,
            "sourceMerges": merges, "conditionRanges": parser.condition_ranges,
            "specialSeparatorPositions": parser.special_positions,
            "warnings": parser.warnings}


def convert_file(excel: Path, output: Path, template: Path | None = None, sheet: str | None = None) -> dict[str, Any]:
    names, rows_by_sheet = read_workbook(excel)
    selected = sheet if sheet in names else names[0]
    rules = Rules.load()
    result = convert_rows(rows_by_sheet[selected], selected, rules=rules)
    mapping = {"TITLE": excel.stem, "SHEET": selected, "SOURCE_FILE": excel.name, "CONTENT": result["markdown"], "MARKDOWN": result["markdown"], "JSON": json.dumps(result["blocks"], ensure_ascii=False, indent=2)}
    make_document(template, output, mapping, ExpCardParser(rows_by_sheet[selected], rules).parse(), layout_options(rules))
    result["output"] = str(output)
    return result


def convert_workbook_to_docx(excel: Path | BinaryIO, output: Path | BinaryIO, template: Path | None = None,
                             sheet: str | None = None, all_sheets: bool = False,
                             title: str | None = None, layout_mode: str | None = None, *,
                             rules: Rules | None = None) -> dict[str, Any]:
    """Write a DOCX directly from parsed Excel blocks, without Markdown."""
    names, rows_by_sheet = read_workbook(excel)
    selected = sheet if sheet in names else (names[0] if names else None)
    if not selected:
        raise ValueError("工作簿没有可用工作表")
    targets = names if all_sheets else [selected]
    rules = rules or Rules.load()
    blocks: list[Block] = []
    warnings: list[dict[str, str]] = []
    for name in targets:
        if len(targets) > 1:
            blocks.append(Block("sheet", name))
        parser = ExpCardParser(rows_by_sheet[name], rules)
        blocks.extend(parser.parse())
        warnings.extend({"sheetName": name, **warning} for warning in parser.warnings)
    source_name = excel.name if isinstance(excel, Path) else "试验卡.xlsx"
    make_document(template, output, {"TITLE": title or Path(source_name).stem, "SHEET": selected, "SOURCE_FILE": source_name}, blocks,
                  layout_options(rules, layout_mode))
    return {"sheetName": selected, "sheets": names, "selectedSheets": targets, "output": str(output) if isinstance(output, Path) else None, "blockCount": len(blocks), "warnings": warnings}
