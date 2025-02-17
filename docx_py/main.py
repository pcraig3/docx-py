from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


document = Document()

# Access the built-in Heading 1 style
heading_1_style = document.styles["Heading 1"]

# Modify font properties
font = heading_1_style.font

# https://stackoverflow.com/questions/60921603/how-do-i-change-heading-font-face-and-size-in-python-docx
rFonts = heading_1_style.element.rPr.rFonts
rFonts.set(qn("w:asciiTheme"), "Franklin Gothic Demi Cond")

font.name = "Franklin Gothic Demi Cond"
font.size = Pt(28)
font.color.rgb = RGBColor(24, 83, 148)
font.bold = False

# Modify paragraph properties
paragraph_format = heading_1_style.paragraph_format
paragraph_format.space_before = Pt(18)  # Space before
paragraph_format.space_after = Pt(0)  # Space after

# Add heading (Heading 1 style is applied automatically)

document.add_heading("Step 1: Review the opportunity", level=1)

p = document.add_paragraph("A plain paragraph having some ")
p.add_run("bold").bold = True
p.add_run(" and some ")
p.add_run("italic.").italic = True

document.add_heading("Heading, level 1", level=1)
document.add_paragraph("Intense quote", style="Intense Quote")

document.add_paragraph("first item in unordered list", style="List Bullet")
document.add_paragraph("first item in ordered list", style="List Number")

records = (
    (3, "101", "Spam"),
    (7, "422", "Eggs"),
    (4, "631", "Spam, spam, eggs, and spam"),
)

table = document.add_table(rows=1, cols=3)
hdr_cells = table.rows[0].cells
hdr_cells[0].text = "Qty"
hdr_cells[1].text = "Id"
hdr_cells[2].text = "Desc"
for qty, id, desc in records:
    row_cells = table.add_row().cells
    row_cells[0].text = str(qty)
    row_cells[1].text = id
    row_cells[2].text = desc

document.add_page_break()

document.save("demo.docx")
