from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


document = Document()

# HEADING 1

# Access the built-in Heading 1 style
heading_1_style = document.styles["Heading 1"]

# Modify font properties
font_1 = heading_1_style.font

# https://stackoverflow.com/questions/60921603/how-do-i-change-heading-font-face-and-size-in-python-docx
rFonts = heading_1_style.element.rPr.rFonts
rFonts.set(qn("w:asciiTheme"), "Franklin Gothic Demi Cond")

font_1.name = "Franklin Gothic Demi Cond"
font_1.size = Pt(28)
font_1.color.rgb = RGBColor(24, 83, 148)
font_1.bold = False

# Modify paragraph properties
heading_1_style.paragraph_format.space_before = Pt(18)  # Space before
heading_1_style.paragraph_format.space_after = Pt(0)  # Space after

# Add heading (Heading 1 style is applied automatically)

document.add_heading("Step 1: Review the opportunity", level=1)

# HEADING 2

heading_2_style = document.styles["Heading 2"]
heading_2_style.base_style = heading_1_style  # Inherit from Heading 1

# Modify font properties
font_2 = heading_2_style.font

rFonts = heading_2_style.element.rPr.rFonts
rFonts.set(qn("w:asciiTheme"), "Franklin Gothic Demi Cond")

font_2.name = None
font_2.size = Pt(24)
font_2.color.rgb = None

document.add_heading("Basic information", level=2)

# BASIC INFORMATION

normal_style = document.styles["Normal"]
normal_style.font.name = "Calibri"
normal_style.font.size = Pt(12)

basic_information = [
    {"key": "OpDiv", "value": "Administration for Community Living"},
    {"key": "Agency", "value": "Administration on Disabilities"},
    {"key": "Subagency", "value": "Office of Independent Living Programs"},
    {
        "key": "Opportunity Name",
        "value": "Centers for Independent Living Competition—Kansas",
    },
    {"key": "Opportunity Number", "value": "HHS-2025-ACL-AOD-IL-0017"},
    {"key": "Federal Assistance Listing", "value": "93.432"},
    {"key": "Application deadline", "value": "June 16, 2025"},
    {
        "key": "Tagline",
        "value": "Helping people in Kansas with significant disabilities to live independently.",
    },
]

for bi in basic_information:
    p = document.add_paragraph("{}: {}".format(bi["key"], bi["value"]))


### SUMMARY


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
