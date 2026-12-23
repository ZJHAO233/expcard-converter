"""Python conversion core for the offline web edition.

The parser follows the existing Python prototype's Excel conventions and keeps
the conversion logic independent from the web server so it can also be used by
CLI or a future desktop wrapper.
"""
from __future__ import annotations

import copy
import json
import re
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

def text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def first_content(row: list[str], rules: Rules, start: int = 0) -> str:
    for value in row[start:]:
        if value and not rules.is_logic(value):
            return value
    return ""


class SheetRows(list):
    """Worksheet values with the original, 0-based merge boundaries intact."""

    def __init__(self, rows, merges):
        super().__init__(rows)
        self.merges = merges


class ExpCardParser:
    def __init__(self, rows: list[list[Any]], rules: Rules | None = None):
        self.rules = rules or Rules.load()
        self.table = self.rules.table
        self.skip_sections = set(self.table["skipSections"])
        self.content_section = self.table["contentSection"]
        self.precondition_section = self.table["preconditionSection"]
        self.header = self.table["header"]
        self.rows = [[text(v) for v in row] for row in rows]
        self.merges = getattr(rows, "merges", None)
        self.blocks: list[Block] = []
        self.in_content = False
        self.skip = False
        self.special_positions: list[list[int]] = []
        self.warnings: list[dict[str, str]] = []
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
        while index < len(self.rows):
            row = self.rows[index]
            a = row[0] if row else ""
            b = row[1] if len(row) > 1 else ""
            if not a and not b:
                index += 1
                continue
            if a == self.header or a in self.table["headerSkipLabels"]:
                index += 1
                continue
            if self._is_title(a):
                self.blocks.append(Block("title", a, source=self._coordinate(index, 0)))
                self.in_content, self.skip = False, False
                index += 1
                continue
            if a in self.skip_sections:
                self.skip = True
                self.in_content = False
                index += 1
                continue
            if a == self.content_section:
                self.in_content, self.skip = True, False
                index += 1
                continue
            if self.skip:
                index += 1
                continue
            if self._is_subtitle(a):
                self.blocks.append(Block("subtitle", self._normalize_title(a), 1, self._title_logic(a), source=self._coordinate(index, 0)))
                index += 1
                continue
            if self._is_number(a):
                block, end = self._parse_number(index)
                self.blocks.append(block)
                index = end
                continue
            index += 1
        return self.blocks

    def _condition_columns(self, row: list[str]) -> tuple[int, int] | None:
        marker = self.table["conditionColumn"]
        if not row or row[0] != self.header or marker not in row:
            return None
        start = row.index(marker)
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
        while cursor < len(self.rows):
            a = self._value(cursor, 0)
            if self._is_title(a):
                source = self._coordinate(cursor, 0)
                # Identically named chapters are independent source sections.
                # Preserve each occurrence without treating it as a warning.
                self.blocks.append(Block("title", a, source=source))
                active = not has_content_marker
                columns = None
                signal_column = None
            elif a == self.content_section:
                active = True
                columns = None
                signal_column = None
            elif a in self.skip_sections:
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
            elif active and self._is_subtitle(a):
                self.blocks.append(Block("subtitle", self._normalize_title(a), 1, self._title_logic(a), source=self._coordinate(cursor, 0)))
            elif active:
                explicit = self._condition_columns(self.rows[cursor])
                if explicit:
                    columns = explicit
                    signal_column = self._signal_column(self.rows[cursor], columns)
                    start = cursor + 1
                elif columns and (self._is_number(a) or self._is_subitem(a)
                                  or (not a and any(self._value(cursor, c) for c in range(*columns)))):
                    start = cursor
                else:
                    # An unrelated row or incompatible header ends inheritance.
                    if a:
                        columns = None
                        signal_column = None
                    cursor += 1
                    continue
                first, last = columns
                end = start
                while end < len(self.rows):
                    heading = self._value(end, 0)
                    if (heading in self.skip_sections or heading in {self.content_section, self.header}
                            or self._is_title(heading) or self._is_subtitle(heading)):
                        break
                    # Any nonnumber text in A starts a different row type.
                    if heading and not (self._is_number(heading) or self._is_subitem(heading)):
                        break
                    end += 1
                blocks = self._parse_condition_range(start, end, first, last)
                if signal_column is not None:
                    self._attach_signal_names(blocks, signal_column, first, last, start, end)
                self.blocks.extend(blocks)
                self.condition_ranges.append({"startRow": cursor + 1, "endRow": end,
                                              "startCol": first + 1, "endCol": last})
                # Empty numbered rows contribute no condition. The recursion
                # above already skips them without reading confirmation cells.
                cursor = end
                continue
            cursor += 1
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

    def _parse_condition_range(self, start: int, end: int, column: int, limit: int) -> list[Block]:
        if column >= limit:
            return []
        blocks: list[Block] = []
        r = start
        while r < end:
            value = self._value(r, column)
            source = self._coordinate(r, column)
            if not value:
                if any(self._value(r, c) for c in range(column + 1, limit)):
                    self._warn(source, "条件列存在空缺，保留右侧实际内容。")
                    blocks.extend(self._parse_condition_range(r, r + 1, column + 1, limit))
                r += 1
                continue
            bottom, right = self.merges.get((r, column), (r, column))
            if bottom >= end or right >= limit:
                self._warn(source, "合并区超出当前条件组边界，已限制在本组内。")
            bottom = min(bottom, end - 1)
            next_col = min(right + 1, limit)
            if right > column or bottom > r:
                source += ":" + self._coordinate(bottom, min(right, limit - 1))
            if bottom > r or any(self._value(r, c) for c in range(next_col, limit)):
                children = self._parse_condition_range(r, bottom + 1, next_col, limit)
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

    def _parse_number(self, index: int) -> tuple[Block, int]:
        row = self.rows[index]
        sequence, b = row[0], row[1] if len(row) > 1 else ""
        if self.rules.is_qualified_logic(b):
            # A/B may be vertically merged. The first operand is on the
            # numbered row itself, followed by rows with blank A and B.
            # Only C/D contain operands; E-G are setpoint/check/remark columns.
            children: list[Block] = []
            cursor = index
            while cursor < len(self.rows):
                current = self.rows[cursor]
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
            current = self.rows[cursor]
            a = current[0] if current else ""
            if self._is_number(a) or self._is_title(a) or self._is_subtitle(a) or a in self.skip_sections or a == self.content_section:
                break
            if self._is_subitem(a) and not a.startswith(sequence + "."):
                break
            values = current[1:5]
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
        for match in re.finditer(r"[（(]\s*([^（）()]+?)\s*[）)]", value):
            if self.rules.is_logic(match.group(1)):
                return match.group(1)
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
        for name in names:
            sheet = workbook[name]
            merges = {(m.min_row - 1, m.min_col - 1): (m.max_row - 1, m.max_col - 1)
                      for m in sheet.merged_cells.ranges}
            rows[name] = SheetRows([list(row) for row in sheet.iter_rows(values_only=True)], merges)
        return names, rows
    finally:
        workbook.close()


def convert_rows(rows: list[list[Any]], sheet: str = "Sheet1", *, rules: Rules | None = None,
                 layout_mode: str | None = None) -> dict[str, Any]:
    rules = rules or Rules.load()
    parser = ExpCardParser(rows, rules)
    blocks = parser.parse()
    options = layout_options(rules, layout_mode)
    layout = plan_document(blocks, options)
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
