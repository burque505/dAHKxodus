"""Builds showcase.docx, the document in the documentation's screenshots: a made-up lease with a title, headings, a
numbered list, a bulleted list, a table with a shaded header row, a comment and a footer. Every name in it is invented.
Needs python-docx (pip install python-docx).   python samples/make_showcase_docx.py samples/showcase.docx"""
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

out = sys.argv[1] if len(sys.argv) > 1 else "showcase.docx"
doc = Document()
doc.core_properties.author = "dAHKxodus"
doc.core_properties.last_modified_by = "dAHKxodus"


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def field(paragraph, code):
    # a simple field (PAGE, NUMPAGES), shown as 1 until it is updated
    run = paragraph.add_run()
    for kind, text in (("begin", None), (None, code), ("separate", None), (None, "1"), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        elif text == code:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = f" {code} "
        else:
            el = OxmlElement("w:t")
            el.text = text
        run._r.append(el)


doc.add_paragraph("Residential Lease Agreement", style="Title")
intro = doc.add_paragraph()
intro.add_run("This Lease is made on ")
intro.add_run("March 1, 2027").bold = True
intro.add_run(" between ")
intro.add_run("Riverbend Properties LLC").bold = True
intro.add_run(' (the "Landlord") and ')
intro.add_run("Jordan Avery").bold = True
intro.add_run(' (the "Tenant"), for the apartment at 418 Willow Lane, Unit 3B.')

doc.add_heading("1. Term and Rent", level=1)
doc.add_paragraph(
    "The Lease begins on April 1, 2027 and ends on March 31, 2028. The Tenant pays the rent on the first day of "
    "each month, by bank transfer or check.")
doc.add_paragraph("Monthly rent of $1,450, due on the first of the month;", style="List Number")
doc.add_paragraph("A late fee of $50 after the fifth day of the month;", style="List Number")
doc.add_paragraph("A security deposit of $1,450, returned within 30 days after the Lease ends.", style="List Number")

doc.add_heading("2. Payment Schedule", level=1)
rows = [("Payment", "Amount", "Due"), ("First month's rent", "$1,450.00", "April 1, 2027"),
        ("Security deposit", "$1,450.00", "April 1, 2027"), ("Parking space (optional)", "$75.00", "Monthly")]
table = doc.add_table(rows=len(rows), cols=3)
table.style = "Table Grid"
table.alignment = WD_TABLE_ALIGNMENT.CENTER
for r, values in enumerate(rows):
    for c, value in enumerate(values):
        cell = table.cell(r, c)
        cell.text = value
        para = cell.paragraphs[0]
        if c == 1:
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if r == 0:
            shade(cell, "0F766E")
            for run in para.runs:
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

doc.add_heading("3. Use of the Premises", level=1)
doc.add_heading("3.1 Occupants", level=2)
occupants = doc.add_paragraph(
    "Only the Tenant and the members of the Tenant's household may live in the apartment. Guests may stay for up to "
    "fourteen days in any six months.")
doc.add_heading("3.2 Pets", level=2)
doc.add_paragraph("One cat or one small dog is allowed, with the Landlord's written consent. The Tenant keeps:")
doc.add_paragraph("the animal's vaccinations up to date;", style="List Bullet")
doc.add_paragraph("the common areas free of pet waste.", style="List Bullet")

doc.add_heading("4. Maintenance and Repairs", level=1)
doc.add_paragraph(
    "The Landlord keeps the building, its heating, plumbing and wiring in good repair. The Tenant reports any damage "
    "promptly and pays for repairs caused by the Tenant's own negligence.")

doc.styles["Normal"].font.size = Pt(11)

doc.add_comment(occupants.runs, text="Check the guest limit against the city's ordinance.", author="Sam Rivera",
                initials="SR")

footer = doc.sections[0].footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer.add_run("Residential Lease, page ")
field(footer, "PAGE")
footer.add_run(" of ")
field(footer, "NUMPAGES")

doc.save(out)
print(out)
