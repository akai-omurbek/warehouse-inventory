#!/usr/bin/env python3
"""Generate a printable blank stock-take PDF whose columns match the
Warehouse Promo Inventory app's data fields, for physical inventarization."""

from fpdf import FPDF

# (label, width mm). Sum must fit landscape A4 usable width (277mm with 10mm margins)
COLUMNS = [
    ("#", 8),
    ("Item name", 44),
    ("Category", 26),
    ("Description", 48),
    ("Qty", 12),
    ("Unit", 16),
    ("Condition", 22),
    ("Location", 31),
    ("Date recd", 23),
    ("Notes", 47),
]
ROWS_PER_PAGE = 19
PAGES = 2
ROW_H = 8.0

pdf = FPDF(orientation="L", unit="mm", format="A4")
pdf.set_auto_page_break(False)
pdf.set_margins(10, 10, 10)

start = 1
for page in range(PAGES):
    pdf.add_page()
    pdf.set_xy(10, 10)

    # Title
    pdf.set_font("Helvetica", "B", 15)
    pdf.set_text_color(26, 26, 26)
    pdf.cell(0, 8, "Warehouse Promo Inventory  -  Stock-Take Sheet", ln=1)

    # Subtitle
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(136, 136, 136)
    pdf.cell(0, 5, "Fill in by hand during the warehouse count, then enter into the app afterwards.", ln=1)
    pdf.ln(1)

    # Meta line (matches the app's header fields)
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(26, 26, 26)
    pdf.cell(0, 6,
             "Unit / Department: ________________________     "
             "Responsible Person: ________________________     "
             "Date: ______________     "
             f"Page {page + 1} of {PAGES}", ln=1)

    # Legend of allowed values
    pdf.set_font("Helvetica", "I", 8)
    pdf.set_text_color(136, 136, 136)
    pdf.cell(0, 5,
             "Category: Clothing / Small Promo / Gifts / Other      "
             "Condition: New / Good / Fair      "
             "Unit: pcs / boxes / sets / packs / pairs", ln=1)
    pdf.ln(1.5)

    # Table header row
    pdf.set_x(10)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_fill_color(26, 26, 26)
    pdf.set_text_color(255, 255, 255)
    pdf.set_draw_color(60, 60, 60)
    for label, w in COLUMNS:
        align = "C" if label in ("#", "Qty") else "L"
        pdf.cell(w, 8, "  " + label if align == "L" else label, border=1, align=align, fill=True)
    pdf.ln(8)

    # Body rows
    pdf.set_draw_color(200, 200, 200)
    for r in range(ROWS_PER_PAGE):
        pdf.set_x(10)
        zebra = (r % 2 == 1)
        for i, (label, w) in enumerate(COLUMNS):
            if zebra:
                pdf.set_fill_color(250, 250, 250)
            if i == 0:
                pdf.set_font("Helvetica", "", 8)
                pdf.set_text_color(180, 180, 180)
                pdf.cell(w, ROW_H, str(start + r), border=1, align="C", fill=zebra)
            else:
                pdf.cell(w, ROW_H, "", border=1, fill=zebra)
        pdf.ln(ROW_H)
    start += ROWS_PER_PAGE

out = "/home/user/warehouse-inventory/Warehouse_StockTake_Form.pdf"
pdf.output(out)
print("Saved", out)
