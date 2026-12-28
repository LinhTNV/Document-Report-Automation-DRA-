from pathlib import Path
from docx import Document
from docx.shared import Pt
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter

SAMPLES = Path(__file__).parent / "samples"


def make_docx(filename, title, headings, rows):
    doc = Document()
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(12)
    doc.add_heading(title, 0)
    doc.add_paragraph("Fictional demonstration document. Not real trade data.")
    table = doc.add_table(rows=1, cols=len(headings))
    table.style = "Table Grid"
    for cell, heading in zip(table.rows[0].cells, headings):
        cell.text = heading
    for row in rows:
        for cell, value in zip(table.add_row().cells, row):
            cell.text = str(value)
    doc.save(SAMPLES / filename)


def create_samples():
    SAMPLES.mkdir(exist_ok=True)
    make_docx(
        "sample_a.docx", "Sample A — goods table",
        ["HS Code", "Goods Description", "Quantity", "Declared Value", "Currency"],
        [
            ["010203", "Demo Product A", "12", "1,234.56", "USD"],
            ["040506", "Demo Product B", "8", "250.00", "EUR"],
        ],
    )
    make_docx(
        "sample_b.docx", "Sample B — different columns",
        ["Amount", "CCY", "Product", "Tariff Code", "Qty"],
        [
            ["1.234,56", "EUR", "Demo Product C", "070809", "5"],
            ["450,50", "USD", "Demo Product D", "101112", "7"],
            ["1,234", "USD", "Ambiguous Demo Product", "131415", "4"],
        ],
    )
    pdf = canvas.Canvas(str(SAMPLES / "sample_c.pdf"), pagesize=letter)
    text = pdf.beginText(72, 720)
    text.setFont("Helvetica", 12)
    for line in [
        "Sample C - labeled records",
        "Fictional demonstration document. Not real trade data.",
        "",
        "Commodity Code: 161718",
        "Item: Demo Product E",
        "Units: 20",
        "Invoice Value: 900.25",
        "Currency: USD",
        "",
        "Commodity Code: 192021",
        "Item: Incomplete Demo Product",
        "Units: 3",
        "Invoice Value: 99.99",
    ]:
        text.textLine(line)
    pdf.drawText(text)
    pdf.save()

    doc = Document()
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(12)
    doc.add_paragraph("Sample D - narrative report").runs[0].bold = True
    doc.add_paragraph("Fictional demonstration document. Not real trade data.")
    doc.add_paragraph(
        "During the reporting period, the company exported 20 units of Demo Product F "
        "(HS code 222324) with a declared value of USD 600.50."
    )
    doc.add_paragraph(
        "For Demo Product G (tariff code 252627), the shipment contained 7 units "
        "and had an invoice value of 350.25 EUR."
    )
    doc.add_paragraph(
        "A shipment of Demo Product H was delivered in several batches; "
        "the final declared value will be confirmed later."
    )
    doc.save(SAMPLES / "sample_d.docx")

    pdf = canvas.Canvas(str(SAMPLES / "sample_e.pdf"), pagesize=letter)
    text = pdf.beginText(72, 720)
    text.setFont("Helvetica", 12)
    for line in [
        "Sample E - narrative report",
        "Fictional demonstration document. Not real trade data.",
        "",
        "The supplier shipped 15 units of Demo Product I (commodity code 282930)",
        "with a total invoice value of USD 750.00.",
        "",
        "The company imported 8 units of Demo Product J (HS code 313233)",
        "with a declared value of EUR 1,234.",
    ]:
        text.textLine(line)
    pdf.drawText(text)
    pdf.save()


if __name__ == "__main__":
    create_samples()
