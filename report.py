from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def add_table(doc, headings, rows, widths):
    table = doc.add_table(rows=1, cols=len(headings))
    table.style = "Table Grid"
    table.autofit = False
    for col, width in zip(table.columns, widths):
        col.width = Inches(width)

    for index, heading in enumerate(headings):
        cell = table.rows[0].cells[index]
        cell.width = Inches(widths[index])
        cell.text = heading
        for run in cell.paragraphs[0].runs:
            run.bold = True
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "E8E8E8")
        cell._tc.get_or_add_tcPr().append(shading)
    repeat = OxmlElement("w:tblHeader")
    table.rows[0]._tr.get_or_add_trPr().append(repeat)

    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].width = Inches(widths[index])
            cells[index].text = str(value)
            if headings[index] in ("Quantity", "Value"):
                cells[index].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    return table


def write_report(output, records, reviews, sources):
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = section.bottom_margin = Inches(1)
    section.left_margin = section.right_margin = Inches(1)

    for style_name in ("Normal", "Title", "Heading 1", "Heading 2"):
        style = doc.styles[style_name]
        style.font.name = "Times New Roman"
        style.font.color.rgb = RGBColor(0, 0, 0)
        fonts = style.element.rPr.rFonts
        for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(qn("w:" + attribute), None)
        style.font.size = Pt(12 if style_name == "Normal" else 18 if style_name == "Title" else 15)
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)
    for border in doc.styles["Title"].element.xpath("./w:pPr/w:pBdr/w:bottom"):
        border.set(qn("w:val"), "nil")

    doc.add_heading("Standardized Trade Report", 0)
    doc.add_paragraph(
        f"Documents: {len(sources)}; accepted records: {len(records)}; "
        f"review items: {len(reviews)}"
    )

    doc.add_heading("Extracted records", level=1)
    if records:
        rows = [
            (r["hs_code"], r["description"], r["quantity"], r["value"],
             r["currency"], r["source"]) for r in records
        ]
        add_table(doc, ["HS code", "Goods description", "Quantity", "Value",
                        "Currency", "Source"], rows, [0.8, 1.75, 0.8, 0.85, 0.95, 1.35])
    else:
        doc.add_paragraph("No records passed validation.")

    doc.add_heading("Items requiring review", level=1)
    if reviews:
        add_table(doc, ["Source", "Reason"], reviews, [1.6, 4.9])
    else:
        doc.add_paragraph("None.")

    doc.add_heading("Source documents", level=1)
    add_table(doc, ["ID", "Filename"], sources, [0.8, 5.7])
    doc.add_paragraph("Source key: D = document, T = table, R = row, "
                      "P = PDF page, L = extracted line or DOCX body block.")
    doc.save(output)
