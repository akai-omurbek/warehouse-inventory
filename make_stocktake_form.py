#!/usr/bin/env python3
"""Generate a printable blank stock-take sheet whose columns match the
Warehouse Promo Inventory app's data fields, for physical inventarization."""

from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Columns mirror the app's Add-Item form. (label, width in mm)
COLUMNS = [
    ("#", 8),
    ("Item name", 44),
    ("Category", 26),
    ("Description", 44),
    ("Qty", 13),
    ("Unit", 17),
    ("Condition", 22),
    ("Location", 31),
    ("Date received", 24),
    ("Notes", 38),
]
ROWS_PER_PAGE = 20
PAGES = 2

GREY = RGBColor(0x88, 0x88, 0x88)
DARK = RGBColor(0x1a, 0x1a, 0x1a)


def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=60, right=60):
    tcPr = cell._tc.get_or_add_tcPr()
    m = OxmlElement("w:tcMar")
    for name, val in (("top", top), ("bottom", bottom), ("start", left), ("end", right)):
        node = OxmlElement(f"w:{name}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        m.append(node)
    tcPr.append(m)


def set_row_height(row, mm):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement("w:trHeight")
    h.set(qn("w:val"), str(int(mm * 56.7)))  # mm -> twips
    h.set(qn("w:hRule"), "atLeast")
    trPr.append(h)


def shade_field(p):
    """Put a light underline-style shaded run feel: just a labelled blank."""
    pass


doc = Document()

# --- Page setup: A4 landscape, slim margins ---
sec = doc.sections[0]
sec.orientation = WD_ORIENT.LANDSCAPE
sec.page_width, sec.page_height = Mm(297), Mm(210)
sec.left_margin = sec.right_margin = Mm(10)
sec.top_margin = sec.bottom_margin = Mm(10)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(9)


def add_header_block(doc, page_no):
    # Title
    t = doc.add_paragraph()
    t.paragraph_format.space_after = Pt(2)
    r = t.add_run("Warehouse Promo Inventory  —  Stock-Take Sheet")
    r.bold = True
    r.font.size = Pt(15)
    r.font.color.rgb = DARK

    sub = doc.add_paragraph()
    sub.paragraph_format.space_after = Pt(6)
    sr = sub.add_run("Fill in by hand during the warehouse count, then enter into the app afterwards.")
    sr.font.size = Pt(9)
    sr.font.color.rgb = GREY

    # Meta line (matches the app header fields)
    meta = doc.add_paragraph()
    meta.paragraph_format.space_after = Pt(4)
    mr = meta.add_run("Unit / Department: ______________________      "
                      "Responsible Person: ______________________      "
                      "Date: ________________      "
                      f"Page {page_no} of {PAGES}")
    mr.font.size = Pt(10)

    # Legend of allowed values (so they can just write the right word)
    leg = doc.add_paragraph()
    leg.paragraph_format.space_after = Pt(6)
    lr = leg.add_run("Category: Clothing / Small Promo / Gifts / Other      "
                     "Condition: New / Good / Fair      "
                     "Unit: pcs / boxes / sets / packs / pairs")
    lr.font.size = Pt(8)
    lr.italic = True
    lr.font.color.rgb = GREY


def add_table(doc, start_index):
    table = doc.add_table(rows=1, cols=len(COLUMNS))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Header row
    hdr = table.rows[0]
    set_row_height(hdr, 8)
    for i, (label, _w) in enumerate(COLUMNS):
        cell = hdr.cells[i]
        set_cell_bg(cell, "1A1A1A")
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(label)
        run.bold = True
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Body rows
    for n in range(ROWS_PER_PAGE):
        row = table.add_row()
        set_row_height(row, 9)
        for i, (label, _w) in enumerate(COLUMNS):
            cell = row.cells[i]
            set_cell_margins(cell)
            if i == 0:  # row number
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                rn = p.add_run(str(start_index + n))
                rn.font.size = Pt(8)
                rn.font.color.rgb = RGBColor(0xBB, 0xBB, 0xBB)
            if n % 2 == 1:
                set_cell_bg(cell, "FAFAFA")

    # Fix column widths (must set on every cell to stick)
    for col_idx, (_label, w) in enumerate(COLUMNS):
        for row in table.rows:
            row.cells[col_idx].width = Mm(w)
    return table


for page in range(PAGES):
    if page > 0:
        doc.add_page_break()
    add_header_block(doc, page + 1)
    add_table(doc, start_index=page * ROWS_PER_PAGE + 1)

out = "/home/user/warehouse-inventory/Warehouse_StockTake_Form.docx"
doc.save(out)
print("Saved", out)
