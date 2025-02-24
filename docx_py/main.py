from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import nsdecls, qn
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

# BASIC INFORMATION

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

# METADATA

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
    document.add_paragraph("{}: {}".format(bi["key"], bi["value"]))


### SUMMARY

document.add_heading("Summary", level=2)

document.add_paragraph(
    "This program funds Centers for Independent Living to provide services to people with significant disabilities, as authorized by the Rehabilitation Act of 1973, as amended (the Act). Centers funded must provide at least the following core services:",
    style="Normal",
)


def add_bullet_item(text, level=0, num_id=10):
    """Adds a properly nested bullet list item in Word."""
    list_styles = ["List Bullet", "List Bullet 2", "List Bullet 3", "List Bullet 4"]
    p = document.add_paragraph(text, style=list_styles[level])

    # Get the paragraph's XML representation
    p_paragraph = p._element
    pPr = p_paragraph.get_or_add_pPr()  # Get or add <w:pPr>

    # Ensure <w:numPr> is created
    numPr = pPr.find(qn("w:numPr"))  # Check if <w:numPr> exists
    if numPr is None:
        numPr = OxmlElement("w:numPr")
        pPr.append(numPr)  # Attach <w:numPr> to paragraph properties

    # Ensure <w:ilvl> is set
    ilvl = numPr.find(qn("w:ilvl"))  # Check if <w:ilvl> exists
    if ilvl is None:
        ilvl = OxmlElement("w:ilvl")
        numPr.append(ilvl)  # Attach <w:ilvl> to numPr
    ilvl.set(qn("w:val"), str(level))  # Set the indentation level

    # Ensure <w:numId> is set
    numId = numPr.find(qn("w:numId"))  # Check if <w:numId> exists
    if numId is None:
        numId = OxmlElement("w:numId")
        numPr.append(numId)  # Attach <w:numId> to numPr
    numId.set(qn("w:val"), str(num_id))  # Set the numbering ID


# Add unordered list items
add_bullet_item("First-level bullet", level=0, num_id=11)  # ● First-level bullet
add_bullet_item("Second-level bullet", level=1, num_id=11)  # ○ Nested bullet
add_bullet_item("Third-level bullet", level=2, num_id=11)  # ▪ Deeper nested bullet


# add_list_item("Information and referral.", level=0, num_id=8)  # Solid disc (●)
# add_list_item("Independent living skills training.", level=0, num_id=8)
# add_list_item("Peer counseling.", level=0, num_id=8)
# add_list_item("Individual and systems advocacy.", level=0, num_id=8)
# add_list_item("Services that.", level=0, num_id=8)

# add_list_item(
#     "Help people transition from nursing homes and other facilities to the community.",
#     level=1,
#     num_id=10,
# )  # Hollow circle (○)
# add_list_item("Assist those at risk of entering facilities.", level=1, num_id=10)
# add_list_item("Help youth transition to postsecondary life.", level=1, num_id=10)

# document.add_paragraph("Information and referral.", style="List Bullet")
# document.add_paragraph("Independent living skills training.", style="List Bullet")
# document.add_paragraph("Peer counseling.", style="List Bullet")
# document.add_paragraph("Individual and systems advocacy.", style="List Bullet")
# document.add_paragraph("Services that:", style="List Bullet")
# document.add_paragraph(
#     "Help people transition from nursing homes and other facilities to the community.",
#     style="List Bullet 2",
# )
# document.add_paragraph(
#     "Assist those at risk of entering facilities.", style="List Bullet 2"
# )
# document.add_paragraph(
#     "Help youth transition to postsecondary life.", style="List Bullet 2"
# )

# document.add_paragraph("11 item in unordered list", style="ListBullet")
# document.add_paragraph("22 item in unordered list", style="ListBullet2")
# document.add_paragraph("33 item in unordered list", style="ListBullet3")

# p.add_run("bold").bold = True
# p.add_run(" and some ")
# p.add_run("italic.").italic = True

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
