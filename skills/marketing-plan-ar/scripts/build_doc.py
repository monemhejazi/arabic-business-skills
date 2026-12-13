"""Turn a Markdown plan into a right-to-left Arabic Word document.

Usage: python build_doc.py plan.md marketing-plan.docx
Supports headings, paragraphs, **bold**, bullet and numbered lists, tables and --- page breaks.
"""
import re
import sys

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    sys.exit("python-docx is missing. Install it with: pip install python-docx")

FONT, DARK = "Arial", "1F3A4D"


def flag(parent, tag, **attributes):
    """Append <w:tag> in the place the Word schema expects, replacing an older one."""
    for old in parent.findall(qn(f"w:{tag}")):
        parent.remove(old)
    element = OxmlElement(f"w:{tag}")
    for name, value in attributes.items():
        element.set(qn(f"w:{name}"), value)
    later = {"bidi": ["spacing", "ind", "jc", "outlineLvl", "rPr"],
             "bidiVisual": ["tblW", "jc", "tblBorders", "tblLayout", "tblCellMar", "tblLook"]}.get(tag, [])
    after = next((child for child in parent if child.tag in {qn(f"w:{name}") for name in later}), None)
    if after is None:
        parent.append(element)
    else:
        after.addprevious(element)


def write(paragraph, text, size, bold=False, color=None):
    """Add text with **bold** parts. Arabic needs its own bold and size marks (bCs, szCs)."""
    flag(paragraph._p.get_or_add_pPr(), "bidi")
    for index, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not part:
            continue
        run, strong = paragraph.add_run(part), bold or index % 2 == 1
        run.font.name, run.font.size, run.bold = FONT, Pt(size), strong
        if color:
            run.font.color.rgb = RGBColor.from_string(color)
        properties = run._r.get_or_add_rPr()
        properties.find(qn("w:rFonts")).set(qn("w:cs"), FONT)
        run.font.complex_script, run.font.rtl, run.font.cs_bold = True, True, strong
        size_mark = OxmlElement("w:szCs")
        size_mark.set(qn("w:val"), str(int(size * 2)))
        properties.find(qn("w:sz")).addnext(size_mark)


def add_table(document, rows):
    width = max(map(len, rows))
    table = document.add_table(rows=len(rows), cols=width)
    table.style, table.alignment = "Table Grid", WD_TABLE_ALIGNMENT.CENTER
    flag(table._tbl.tblPr, "bidiVisual")
    size = 10 if width <= 5 else 9 if width <= 8 else 8
    table.autofit = False
    longest = [max(len(row[c]) if c < len(row) else 0 for row in rows) for c in range(width)]
    weights = [min(max(length, 8), 60) ** 0.6 for length in longest]
    widths = [Cm(17 * weight / sum(weights)) for weight in weights]
    for column, column_width in zip(table.columns, widths):
        column.width = column_width
    for r, row in enumerate(rows):
        for c in range(width):
            cell = table.cell(r, c)
            cell.width = widths[c]
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(2)
            paragraph.paragraph_format.space_before = Pt(2)
            write(paragraph, row[c] if c < len(row) else "", size, bold=r == 0, color="FFFFFF" if r == 0 else None)
            if r == 0:
                flag(cell._tc.get_or_add_tcPr(), "shd", val="clear", color="auto", fill=DARK)
        flag(table.rows[r]._tr.get_or_add_trPr(), "cantSplit")
    flag(table.rows[0]._tr.get_or_add_trPr(), "tblHeader")
    document.add_paragraph().paragraph_format.space_after = Pt(4)


def build(source, target):
    with open(source, encoding="utf-8-sig") as handle:
        lines = handle.read().splitlines()
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2)
    section.top_margin = section.bottom_margin = Cm(2)
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        i += 1
        if not line or line.startswith("```"):
            continue
        if line.startswith("|"):
            block = [line]
            while i < len(lines) and lines[i].strip().startswith("|"):
                block.append(lines[i].strip())
                i += 1
            rows = [[c.strip().replace(r"\|", "|") for c in re.split(r"(?<!\\)\|", b.strip("|"))] for b in block]
            add_table(document, [r for r in rows if not all(re.fullmatch(r":?-+:?", c) for c in r)])
            continue
        if re.fullmatch(r"-{3,}", line):
            document.add_page_break()
            continue
        heading = re.match(r"(#{1,4})\s+(.*)", line)
        item = re.match(r"([-*•]|\d+[.)])\s+(.*)", line)
        if heading:
            level = len(heading.group(1))
            paragraph = document.add_paragraph(style=f"Heading {level}")
            paragraph.paragraph_format.space_before = Pt(0 if level == 1 else 14)
            paragraph.paragraph_format.space_after = Pt(6)
            write(paragraph, heading.group(2), {1: 22, 2: 16, 3: 13}.get(level, 12), bold=True, color=DARK)
        elif item:
            numbered = item.group(1)[0].isdigit()
            paragraph = document.add_paragraph()
            paragraph.paragraph_format.left_indent = Cm(0.8)
            paragraph.paragraph_format.first_line_indent = Cm(-0.5)
            paragraph.paragraph_format.space_after = Pt(3)
            write(paragraph, f"{item.group(1) if numbered else '•'} {item.group(2)}", 11.5)
        else:
            paragraph = document.add_paragraph()
            paragraph.paragraph_format.space_after = Pt(6)
            paragraph.paragraph_format.line_spacing = 1.2
            write(paragraph, line, 11.5)
    document.save(target)
    print(f"الملف: {target}")


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8")
    if len(sys.argv) != 3:
        sys.exit("الاستعمال: python build_doc.py plan.md marketing-plan.docx")
    build(sys.argv[1], sys.argv[2])
