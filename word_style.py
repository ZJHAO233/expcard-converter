"""Built-in engineering report style; independent of logic and layout rules."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor


BODY_INDENT_PT = 38
DEPTH_STEP_PT = 18
MARKER_WIDTH_PT = 26
INK = "18212B"
ACCENT = "253E54"
MUTED = "52616C"
RULE = "B8C5CE"


def _element(tag, **attrs):
    element = OxmlElement(f"w:{tag}")
    for key, value in attrs.items():
        element.set(qn(f"w:{key}"), str(value))
    return element


def _font(target, east_asia, size, *, bold=False, color=INK, latin="Calibri"):
    target.font.name = latin
    target.font.size = Pt(size)
    target.font.bold = bold
    target.font.color.rgb = RGBColor.from_string(color)
    rfonts = target._element.get_or_add_rPr().rFonts
    rfonts.set(qn("w:eastAsia"), east_asia)
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        rfonts.attrib.pop(qn(f"w:{attr}"), None)


def _border(paragraph_or_style, side, color=RULE, size=5, space=4):
    ppr = paragraph_or_style._element.get_or_add_pPr()
    borders = ppr.find(qn("w:pBdr"))
    if borders is None:
        borders = _element("pBdr")
        ppr.insert_element_before(borders, "w:shd", "w:tabs", "w:spacing", "w:ind", "w:jc")
    old = borders.find(qn(f"w:{side}"))
    if old is not None:
        borders.remove(old)
    borders.append(_element(side, val="single", sz=size, space=space, color=color))


def _style(doc, name, east_asia, size, *, bold=False, color=INK,
           before=0, after=0, left=0, line=1.25, keep=False):
    style = doc.styles[name]
    _font(style, east_asia, size, bold=bold, color=color,
          latin="Arial" if bold else "Calibri")
    fmt = style.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt.left_indent = Pt(left)
    fmt.right_indent = Pt(0)
    fmt.first_line_indent = Pt(0)
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line
    fmt.keep_with_next = keep
    fmt.keep_together = True
    fmt.widow_control = True
    fmt.page_break_before = False
    # Explicitly disable grid snapping so line spacing is controlled by style.
    ppr = style._element.get_or_add_pPr()
    ppr.insert_element_before(_element("snapToGrid", val="0"), "w:spacing", "w:ind", "w:jc")
    return style


def _field(paragraph, instruction, fallback):
    run = paragraph.add_run()
    run._r.append(_element("fldChar", fldCharType="begin"))
    instr = _element("instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    run._r.append(instr)
    run._r.append(_element("fldChar", fldCharType="separate"))
    result = _element("t")
    result.text = fallback
    run._r.append(result)
    run._r.append(_element("fldChar", fldCharType="end"))


def _short_condition_links(lines):
    """Keep compact condition lists together, without locking large sections."""
    links = set()
    start = 0
    while start < len(lines):
        if lines[start].kind != "item":
            start += 1
            continue
        end = start + 1
        while end < len(lines) and lines[end].kind == "item":
            end += 1
        # Estimate wrapped rows conservatively at the narrowest indent.
        # The cap limits blank space at the bottom of the previous page.
        rows = sum(max(1, (len(line.text) + 29) // 30) for line in lines[start:end])
        if rows <= 5:
            links.update(range(start, end - 1))
        start = end
    return links


def create_engineering_document(title, lines):
    """Make a restrained A4 report with real outline levels and hanging lists."""
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.top_margin, section.bottom_margin = Mm(21), Mm(20)
    section.left_margin, section.right_margin = Mm(25), Mm(23)
    section.header_distance, section.footer_distance = Mm(9), Mm(9)

    props = doc.core_properties
    props.title = title
    props.subject = "试验卡控制逻辑说明"
    props.author = ""
    props.keywords = "试验卡, 控制逻辑"

    _style(doc, "Normal", "宋体", 12, after=2, line=1.25)
    _style(doc, "Title", "黑体", 21, bold=True, color=ACCENT,
           after=15, line=1.15, keep=True)
    _style(doc, "Heading 1", "黑体", 16, bold=True, color=ACCENT,
           before=13, after=6, line=1.18, keep=True)
    _style(doc, "Heading 2", "黑体", 14, bold=True, color=INK,
           before=11, after=4, line=1.2, keep=True)
    _style(doc, "Heading 3", "黑体", 12, bold=True, color=ACCENT,
           before=5, after=3, left=12, line=1.2, keep=True)
    for name in ("Header", "Footer"):
        _style(doc, name, "宋体", 9, color=MUTED, line=1.0)

    header = section.header.paragraphs[0]
    header.style = "Header"
    header.add_run("控制逻辑说明书")
    _border(header, "bottom", size=4, space=6)
    footer = section.footer.paragraphs[0]
    footer.style = "Footer"
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("第 ")
    _field(footer, "PAGE", "1")
    footer.add_run(" 页  /  共 ")
    _field(footer, "NUMPAGES", "1")
    footer.add_run(" 页")
    _border(footer, "top", size=4, space=6)

    heading = doc.add_paragraph(title, style="Title")
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _border(heading, "bottom", color=ACCENT, size=8, space=8)

    multi_sheet = any(line.kind == "sheet" for line in lines)
    short_links = _short_condition_links(lines)
    for index, line in enumerate(lines):
        if line.kind == "sheet":
            p = doc.add_paragraph(line.text, style="Heading 1")
            p._p.get_or_add_pPr().insert_element_before(
                _element("shd", val="clear", color="auto", fill="E8EEF2"),
                "w:tabs", "w:spacing", "w:ind", "w:jc")
            _border(p, "left", color=ACCENT, size=20, space=7)
            p.paragraph_format.left_indent = Pt(12)
        elif line.kind == "title":
            p = doc.add_paragraph(line.text, style="Heading 2" if multi_sheet else "Heading 1")
        elif line.kind == "subtitle":
            p = doc.add_paragraph(line.text, style="Heading 3" if multi_sheet else "Heading 2")
            p.paragraph_format.left_indent = Pt(12)
            p.paragraph_format.space_before = Pt(5)
            p.paragraph_format.space_after = Pt(3)
        elif line.kind == "item":
            p = doc.add_paragraph(style="Normal")
            indent = BODY_INDENT_PT + DEPTH_STEP_PT * line.depth
            fmt = p.paragraph_format
            fmt.left_indent = Pt(indent)
            fmt.first_line_indent = Pt(-MARKER_WIDTH_PT)
            fmt.tab_stops.add_tab_stop(Pt(indent), WD_TAB_ALIGNMENT.LEFT)
            # Keep a visible group label with its first child; allow long groups
            # to flow across pages rather than forcing the entire group together.
            parent = (index + 1 < len(lines) and lines[index+1].kind == "item"
                      and lines[index+1].depth > line.depth)
            fmt.keep_with_next = parent or index in short_links
            if index + 1 < len(lines) and lines[index+1].kind == "item" and line.depth > lines[index+1].depth:
                fmt.space_after = Pt(4)
            marker = p.add_run(f"{line.marker}\t" if line.marker else "")
            _font(marker, "宋体", 12, bold=parent, color=MUTED)
            # Color only a literal review annotation; never modify the text.
            txt = line.text
            split = txt.rfind("【")
            has_review = split >= 0 and txt.endswith("】") and ("复核" in txt[split:] or "保留原文" in txt[split:])
            run = p.add_run(txt[:split] if has_review else txt)
            if parent:
                _font(run, "黑体", 12, bold=True, color=ACCENT)
            if has_review:
                _font(p.add_run(txt[split:]), "黑体", 11, color="805326")
    return doc
