"""Formal A4 engineering document, based on the approved original-header sample.

Consumes converter.convert_rows results without parsing or reinterpreting the
conditions. Uses python-docx with an optional local logo.
"""
from __future__ import annotations

from collections.abc import Collection
from math import ceil
from pathlib import Path
import unicodedata

from docx import Document
from docx.document import Document as WordDocument
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor


_LOGO = Path(__file__).resolve().parent / "assets" / "engineering-logo.png"
_CENTER = WD_ALIGN_PARAGRAPH.CENTER
_LEFT = WD_ALIGN_PARAGRAPH.LEFT
_HEADER_WIDTHS = (74.436, 87.507, 19.121)


def _xml(tag, **attrs):
    el = OxmlElement("w:" + tag)
    for key, value in attrs.items():
        el.set(qn("w:" + key), str(value))
    return el


def _font(target, size=12, chinese="宋体", bold=False):
    target.font.name = "Times New Roman"
    target.font.size = Pt(size)
    target.font.bold = bold
    target.font.color.rgb = RGBColor.from_string("000000")
    fonts = target._element.get_or_add_rPr().rFonts
    for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        fonts.attrib.pop(qn("w:" + key), None)
    fonts.set(qn("w:eastAsia"), chinese)
    fonts.set(qn("w:cs"), "Times New Roman")


def _style(doc, name, size, chinese="宋体", bold=False, *, before=0,
           after=0, line=1.2, keep=False, together=True):
    s = doc.styles[name] if name in doc.styles else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    _font(s, size, chinese, bold)
    f = s.paragraph_format
    f.alignment = _LEFT
    f.space_before, f.space_after = Pt(before), Pt(after)
    f.line_spacing = line
    f.first_line_indent = f.left_indent = f.right_indent = Pt(0)
    f.keep_with_next, f.keep_together, f.widow_control = keep, together, True
    f.page_break_before = False
    s._element.get_or_add_pPr().insert_element_before(_xml("snapToGrid", val=0), "w:spacing", "w:ind", "w:jc")
    return s


def _paragraph(container, value="", *, sty=None, align=None, before=None,
               after=None, size=None, bold=False, chinese="宋体"):
    p = container.add_paragraph(style=sty)
    run = p.add_run(value)
    if size is not None:
        _font(run, size, chinese, bold)
    if align is not None:
        p.alignment = align
    if before is not None:
        p.paragraph_format.space_before = Pt(before)
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def _begin_field(p, code):
    p.add_run()._r.append(_xml("fldChar", fldCharType="begin", dirty="true"))
    instr = _xml("instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " " + code + " "
    p.add_run()._r.append(instr)
    p.add_run()._r.append(_xml("fldChar", fldCharType="separate"))


def _end_field(p):
    p.add_run()._r.append(_xml("fldChar", fldCharType="end"))


def _field(p, code, cached="—"):
    _begin_field(p, code)
    p.add_run(cached)
    _end_field(p)


def _cell_text(cell, value, size=10.5, bold=False, align=_LEFT):
    p = cell.paragraphs[0]
    p.clear()
    p.alignment = align
    f = p.paragraph_format
    f.space_before = f.space_after = Pt(0)
    f.line_spacing = 1.1
    # Long warnings and revision notes may flow over page boundaries.
    f.keep_together = False
    _font(p.add_run(value), size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return p


def _table_style(table, widths):
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for col, mm in zip(table.columns, widths):
        col.width = Mm(mm)
    for row in table.rows:
        for cell, mm in zip(row.cells, widths):
            cell.width = Mm(mm)
    pr = table._tbl.tblPr
    borders = _xml("tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(_xml(side, val="single", sz=4, color="000000"))
    pr.insert_element_before(borders, "w:tblLayout", "w:tblCellMar", "w:tblLook")
    margins = _xml("tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        margins.append(_xml(side, w=85, type="dxa"))
    pr.insert_element_before(margins, "w:tblLook")


def _header_p(p, center=False):
    p.alignment = _CENTER if center else _LEFT
    f = p.paragraph_format
    f.space_before = f.space_after = Pt(0)
    f.left_indent = f.right_indent = f.first_line_indent = Pt(0)
    f.line_spacing = Pt(10)
    f.keep_with_next = False
    p._p.get_or_add_pPr().insert_element_before(_xml("snapToGrid", val=0), "w:spacing", "w:ind", "w:jc")


def _short_header(value, limit):
    # Repeated headers must leave enough room for the body. The complete
    # unabridged values are always retained in the cover/revision table.
    value = " ".join(value.split())
    return value if len(value) <= limit else value[:limit - 1] + "…"


def _header_lines(value, capacity):
    # Conservative allowance for line wrapping in fixed-width header cells.
    # East Asian characters at 8 pt are roughly twice Latin glyph widths.
    units = sum(1 if unicodedata.east_asian_width(c) in "WFA" else 0.65 for c in value)
    return max(1, ceil(units / capacity))


def _header_values(meta):
    middle = (
        "名称: " + _short_header(meta["headerTitle"], 108),
        "卷册检索号: " + _short_header(meta["documentCode"], 108),
        "项目名称: " + _short_header(meta["headerProject"], 108),
    )
    right = ("版本", _short_header(meta["version"], 20))
    lines = max(sum(_header_lines(v, 25) for v in middle),
                sum(_header_lines(v, 5) for v in right))
    # Normally 28 mm, as in the accepted sample; increase only when metadata
    # needs more space. The row itself is an AT_LEAST height, never EXACT.
    top_mm = 28 + max(0, lines - 3) * 3.7
    return middle, right, top_mm


def _header(header, middle, right):
    # Match the original three-column logo/name/version layout. Its full width
    # is intentionally wider than the 160 mm body, as in the approved sample.
    for child in list(header._element):
        header._element.remove(child)
    p = header.add_paragraph()
    _header_p(p)
    p.paragraph_format.line_spacing = Pt(1)
    _font(p.add_run(""), 1)
    t = header.add_table(rows=1, cols=3, width=Mm(sum(_HEADER_WIDTHS)))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    pr = t._tbl.tblPr
    tw = pr.find(qn("w:tblW"))
    tw.set(qn("w:w"), str(round(sum(_HEADER_WIDTHS) * 1440 / 25.4)))
    tw.set(qn("w:type"), "dxa")
    borders = _xml("tblBorders")
    for name, size in (("top", 12), ("left", 12), ("bottom", 12), ("right", 12), ("insideH", 2), ("insideV", 8)):
        borders.append(_xml(name, val="single", color="000000", sz=size, space=0))
    pr.insert_element_before(borders, "w:tblLayout", "w:tblCellMar", "w:tblLook")
    margins = _xml("tblCellMar")
    for name, width in (("top", 40), ("bottom", 40), ("left", 80), ("right", 80)):
        margins.append(_xml(name, w=width, type="dxa"))
    pr.insert_element_before(margins, "w:tblLook")
    for col, width in zip(t.columns, _HEADER_WIDTHS):
        col.width = Mm(width)
    row = t.rows[0]
    row.height, row.height_rule = Mm(15.5), WD_ROW_HEIGHT_RULE.AT_LEAST
    for cell, width in zip(row.cells, _HEADER_WIDTHS):
        cell.width = Mm(width)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = row.cells[0].paragraphs[0]
    _header_p(p, True)
    p.paragraph_format.line_spacing = 1.0
    if _LOGO.is_file():
        p.add_run().add_picture(str(_LOGO), width=Mm(69.638))
    else:
        _font(p.add_run("工程文件"), 11, "黑体", bold=True)
    for col, values in ((1, middle), (2, right)):
        for i, value in enumerate(values):
            p = row.cells[col].paragraphs[0] if i == 0 else row.cells[col].add_paragraph()
            _header_p(p, col == 2)
            _font(p.add_run(value), 8)
    p = header.add_paragraph()
    _header_p(p)
    p.paragraph_format.line_spacing = Pt(1)
    _font(p.add_run(""), 1)


class _NativeLists:
    """Word multilevel numbering with a fresh list per title/subtitle."""

    def __init__(self, doc):
        self.root = doc.part.numbering_part.element
        self.abstract_id = max([int(x.get(qn("w:abstractNumId"))) for x in self.root.findall(qn("w:abstractNum"))] + [-1]) + 1
        self.num_id = max([int(x.get(qn("w:numId"))) for x in self.root.findall(qn("w:num"))] + [0])
        abstract = _xml("abstractNum", abstractNumId=self.abstract_id)
        abstract.append(_xml("multiLevelType", val="multilevel"))
        for depth in range(9):
            level = _xml("lvl", ilvl=depth)
            level.append(_xml("start", val=1))
            fmt = ("decimal", "lowerLetter", "decimal", "bullet", "bullet", "bullet", "bullet", "bullet", "bullet")[depth]
            level.append(_xml("numFmt", val=fmt))
            level.append(_xml("suff", val="tab"))
            # Differentiate the first condition from a source heading such as
            # "1.相或". Keep each deeper level visually distinct as well.
            marker = {0: "(%1)", 1: "%2.", 2: "%3)"}.get(depth, "○" if depth % 2 else "•")
            level.append(_xml("lvlText", val=marker))
            level.append(_xml("lvlJc", val="left"))
            ppr = _xml("pPr")
            left = 840 + depth * 360
            tabs = _xml("tabs")
            tabs.append(_xml("tab", val="num", pos=left))
            ppr.append(tabs)
            ppr.append(_xml("ind", left=left, hanging=480))
            level.append(ppr)
            rpr = _xml("rPr")
            rpr.append(_xml("rFonts", ascii="Times New Roman", hAnsi="Times New Roman", eastAsia="宋体"))
            level.append(rpr)
            abstract.append(level)
        nums = self.root.findall(qn("w:num"))
        if nums:
            nums[0].addprevious(abstract)
        else:
            self.root.append(abstract)

    def reset(self):
        self.num_id += 1
        num = _xml("num", numId=self.num_id)
        num.append(_xml("abstractNumId", val=self.abstract_id))
        override = _xml("lvlOverride", ilvl=0)
        override.append(_xml("startOverride", val=1))
        num.append(override)
        self.root.append(num)

    def apply(self, p, depth):
        # OOXML supports nine list levels. For deeper imported trees retain
        # native list membership at level 8 while continuing visual indentation.
        depth = max(0, int(depth))
        npr = p._p.get_or_add_pPr().get_or_add_numPr()
        npr.get_or_add_ilvl().val = min(8, depth)
        npr.get_or_add_numId().val = self.num_id
        p.paragraph_format.left_indent = Pt(42 + min(depth, 15) * 18)
        p.paragraph_format.first_line_indent = Pt(-24)


def _text(value, fallback=""):
    if value is None or not str(value).strip():
        return fallback
    return str(value)


def _metadata(options, title):
    options = options or {}
    defaults = {
        "projectName": "待填写", "documentTitle": _text(title, "控制逻辑说明书"),
        "documentCode": "待填写", "version": "样稿", "organization": "待填写",
        "author": "待填写", "reviewer": "待填写", "approver": "待填写", "date": "待填写",
        "overview": "待填写", "basis": "待填写", "hardware": "待填写",
        "revisionNote": "",
    }
    meta = {key: _text(options.get(key), default) for key, default in defaults.items()}
    for key, fallback in (("headerTitle", "documentTitle"), ("headerProject", "projectName")):
        meta[key] = _text(options.get(key), meta[fallback])
    # Explicit blank revision fields must stay blank, especially when the
    # cover date is a placeholder. Older callers without these fields retain
    # the previous fallback to cover metadata.
    for key, fallback in (("revisionDate", "date"), ("revisionAuthor", "author")):
        meta[key] = options.get(key, "") if key in options else ("" if meta[fallback] == "待填写" else meta[fallback])
    return meta


def _heading(doc, entry, ids):
    level, title, key = entry
    p = doc.add_heading(title, level=level)
    number = ids[key]
    p._p.insert(1 if p._p.pPr is not None else 0, _xml("bookmarkStart", id=number, name=key))
    p._p.append(_xml("bookmarkEnd", id=number))
    return p


def _contents(doc, entries):
    _paragraph(doc, "目  录", sty="Doc Front Title", align=_CENTER)
    # A genuine TOC field, with readable/clickable cached titles before it is
    # refreshed in Word. Page references have a placeholder rather than an
    # invented page number because python-docx does not paginate documents.
    for i, (level, text, key) in enumerate(entries):
        p = doc.add_paragraph(style=f"TOC {level}")
        if i == 0:
            _begin_field(p, 'TOC \\o "1-2" \\h \\z \\u')
        hyperlink = _xml("hyperlink", anchor=key, history=1)
        run = _xml("r")
        # Preserve the actual layout title, including whitespace and line breaks.
        for j, line in enumerate(text.split("\n")):
            if j:
                run.append(_xml("br"))
            t = _xml("t")
            t.set(qn("xml:space"), "preserve")
            t.text = line
            run.append(t)
        hyperlink.append(run)
        p._p.append(hyperlink)
        p.add_run("\t")
        _field(p, "PAGEREF " + key + " \\h")
        if i + 1 == len(entries):
            _end_field(p)


def _cover(doc, meta, top_mm):
    # Traditional design-institute cover: two centered title lines, a compact
    # signature block, and the issuing organization/date at the bottom.
    long_values = sum(max(0, len(meta[k]) - 30) for k in
                      ("projectName", "documentTitle", "organization", "author", "reviewer", "approver", "date", "documentCode", "version"))
    compact = min(1, ((top_mm - 28) + long_values * 0.2) / 65)
    gap = lambda value: round(value * (1 - 0.75 * compact))
    def filled(key):
        return "" if meta[key] == "待填写" else meta[key]

    _paragraph(doc, filled("projectName") or "项目名称", align=_CENTER,
               size=22, bold=True, chinese="黑体", before=gap(90), after=gap(32))
    _paragraph(doc, meta["documentTitle"], align=_CENTER,
               size=22, bold=True, chinese="黑体", after=gap(100))
    for index, (label, key) in enumerate((("批准", "approver"), ("审核", "reviewer"), ("编写", "author"))):
        p = _paragraph(doc, label + "：" + filled(key), size=18, bold=True,
                       before=0 if index == 0 else gap(22), after=gap(15))
        p.paragraph_format.left_indent = Pt(96)
        p.paragraph_format.right_indent = Mm(15)
        p.paragraph_format.keep_together = False
    # Document ID/version are already in the original three-column header.
    # Retain the full values on the cover only if the running header abbreviates them.
    if len(meta["documentCode"]) > 108 or len(meta["version"]) > 20:
        _paragraph(doc, "卷册检索号：" + meta["documentCode"] + "　版本：" + meta["version"], align=_CENTER, size=11, before=8)
    _paragraph(doc, filled("organization") or "编制单位：____________________", align=_CENTER,
               size=16, bold=True, chinese="黑体", before=gap(205), after=14)
    _paragraph(doc, filled("date") or "　　　　年　　　月　　　日", align=_CENTER, size=16, bold=True)


def _general_paragraphs(doc, value):
    """One editable paragraph per user-entered line, matching the reference."""
    for line in value.splitlines():
        if line.strip():
            p = _paragraph(doc, line.strip(), after=5)
            p.paragraph_format.first_line_indent = Pt(24)


def create_formal_document(results: list[dict], options: dict, *, title: str, source_name: str,
                           empty_sheets: Collection[str] = ()) -> WordDocument:
    """Build an editable DOCX for one or more selected, already-converted sheets.

    ``options`` accepts projectName, documentTitle, documentCode, version,
    organization, author, reviewer, approver, date, overview, basis, hardware,
    and revisionNote. Unfilled engineering facts are explicitly marked;
    pagination is deferred to Word (including TOC and total page fields).
    The caller owns saving the returned document. Names in ``empty_sheets``
    appear only in the source-sheet appendix, not in the engineering body.
    """
    meta = _metadata(options, title)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin = sec.right_margin = Mm(25)
    middle, right, top_mm = _header_values(meta)
    sec.top_margin, sec.bottom_margin = Mm(top_mm), Mm(20)
    sec.header_distance = sec.footer_distance = Mm(9)
    sec.different_first_page_header_footer = False
    doc.core_properties.title = meta["documentTitle"][:255]
    doc.core_properties.subject = meta["projectName"][:255]
    doc.core_properties.author = _text((options or {}).get("author"))[:255]
    doc.core_properties.keywords = "控制逻辑；工程说明书"

    _style(doc, "Normal", 12, after=1, together=False)
    _style(doc, "Heading 1", 18, "黑体", True, before=15, after=7, keep=True)
    _style(doc, "Heading 2", 16, "黑体", True, before=9, after=4, keep=True)
    _style(doc, "Heading 3", 12, bold=True, before=5, after=3, keep=True)
    _style(doc, "Doc Front Title", 18, "黑体", True, after=14, keep=True)
    _style(doc, "Header", 9, line=1.0)
    _style(doc, "Footer", 9, line=1.0)
    _style(doc, "Logic Condition", 12, after=1, together=False)
    _style(doc, "TOC 1", 10.5, bold=True, before=2, line=1.0)
    _style(doc, "TOC 2", 10.5, line=1.0)
    for level in (1, 2):
        f = doc.styles[f"TOC {level}"].paragraph_format
        f.left_indent = Pt(0 if level == 1 else 17)
        f.tab_stops.add_tab_stop(Mm(156), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    for h in (sec.first_page_header, sec.header):
        _header(h, middle, right)
    p = sec.footer.paragraphs[0]
    p.style = "Footer"
    p.alignment = _CENTER
    p.add_run("第 ")
    _field(p, "PAGE")
    p.add_run(" 页 / 共 ")
    _field(p, "NUMPAGES")
    p.add_run(" 页")

    _cover(doc, meta, top_mm)
    # An extra page-break paragraph after a nearly full cover may spill onto
    # a blank page. Put the break on the next actual heading instead.
    revision_heading = _paragraph(doc, "版本控制", sty="Doc Front Title", align=_CENTER)
    revision_heading.paragraph_format.page_break_before = True
    tab = doc.add_table(rows=5, cols=4)
    _table_style(tab, (23, 35, 29, 73))
    rows = [("版本", "时间", "人员", "修订内容"),
             (meta["version"], meta["revisionDate"], meta["revisionAuthor"], meta["revisionNote"]),
            ("", "", "", ""), ("", "", "", ""), ("", "", "", "")]
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            _cell_text(tab.cell(i, j), value, bold=i == 0, align=_CENTER)
        tab.rows[i].height = Mm(11)
        tab.rows[i].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    tab.rows[0]._tr.get_or_add_trPr().append(_xml("tblHeader"))
    doc.add_page_break()

    entries = [(1, "1. 总则", "general")]
    by_key = {"general": entries[0]}
    body_results = [res for res in results if res["sheetName"] not in empty_sheets]
    for i, res in enumerate(body_results, 2):
        entry = (1, f"{i}. {res['sheetName']}", f"sheet_{i}")
        entries.append(entry)
        by_key[entry[2]] = entry
        for j, line in enumerate(res["layout"]):
            if line["kind"] in {"title", "sheet"}:
                entry = (2, line["text"], f"device_{i}_{j}")
                entries.append(entry)
                by_key[entry[2]] = entry
    warnings = []
    for res in results:
        sheet = res["sheetName"]
        if sheet in empty_sheets:
            warnings.append((sheet, "—", "未识别到条件项，未编入正文，请核对原表。"))
        warnings.extend((sheet, w["source"], w["message"]) for w in res["warnings"])
    if warnings:
        entries.append((1, "附录A  原表说明", "review"))
    ids = {key: i + 1 for i, (_, _, key) in enumerate(entries)}
    _contents(doc, entries)
    doc.add_page_break()

    _heading(doc, entries[0], ids)
    for label, value in (
        ("1.1  概述", meta["overview"]),
        ("1.2  编制依据", f"本说明书由《{_text(source_name, '待填写')}》试验卡转换整理而成。正式编制依据：{meta['basis']}"),
        ("1.3  硬件配置", meta["hardware"]),
        ("1.4  编制说明", "逻辑内容及层级依据原试验卡整理。原表中含义不明确的逻辑名称保持原文及结构。"),
    ):
        doc.add_heading(label, level=3)
        _general_paragraphs(doc, value)

    lists = _NativeLists(doc)
    for i, res in enumerate(body_results, 2):
        if i == 2:
            doc.add_page_break()
        _heading(doc, by_key[f"sheet_{i}"], ids)
        lists.reset()
        lines = res["layout"]
        for j, line in enumerate(lines):
            kind, value = line["kind"], line["text"]
            if kind in {"title", "sheet"}:
                _heading(doc, by_key[f"device_{i}_{j}"], ids)
                lists.reset()
            elif kind == "subtitle":
                doc.add_heading(value, level=3)
                lists.reset()
            elif kind == "item":
                depth = line["depth"]
                p = doc.add_paragraph(style="Logic Condition")
                lists.apply(p, depth)
                parent = j + 1 < len(lines) and lines[j + 1]["kind"] == "item" and lines[j + 1]["depth"] > depth
                p.paragraph_format.keep_with_next = parent
                # Omit software-generated review annotations from the formal
                # document, without changing or resolving original operands.
                run = p.add_run(formal_condition_text(value))
                if parent:
                    _font(run, 12, bold=True)

    if warnings:
        doc.add_page_break()
        _heading(doc, entries[-1], ids)
        intro = ("以下为未识别到条件项的工作表，以及原表中存在的空项、重复章节及逻辑含义不明确的内容说明。"
                 if empty_sheets else "以下为原表中存在的空项、重复章节及逻辑含义不明确的内容说明。")
        _paragraph(doc, intro, after=8, size=11)
        widths = (45, 31, 84)
        table = doc.add_table(rows=1, cols=3)
        _table_style(table, widths)
        for col, text in enumerate(("工作表", "单元格", "说明")):
            _cell_text(table.cell(0, col), text, bold=True)
        table.rows[0]._tr.get_or_add_trPr().append(_xml("tblHeader"))
        for row_values in warnings:
            row = table.add_row()
            # Keep normal warnings whole, but allow exceptionally long cell
            # contents to flow onto the next page rather than clip them.
            if max(map(len, row_values)) < 350:
                row._tr.get_or_add_trPr().append(_xml("cantSplit"))
            for j, (value, width) in enumerate(zip(row_values, widths)):
                row.cells[j].width = Mm(width)
                _cell_text(row.cells[j], value)

    update = doc.settings.element.find(qn("w:updateFields"))
    if update is None:
        update = _xml("updateFields", val="true")
        doc.settings.element.insert_element_before(update, "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat")
    else:
        update.set(qn("w:val"), "true")
    return doc


def formal_condition_text(value: str) -> str:
    """Replace generated labels with neutral description, not new logic."""
    return (value.replace("【需复核】", "【含义未明确】")
            .replace("【保留原名，待复核】", "【保留原名】"))


__all__ = ["create_formal_document", "formal_condition_text"]
