import docx
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor
import zipfile
import os
from lxml import etree
from docx.enum.style import WD_STYLE_TYPE


existing_document = "template.docx"
document = Document(existing_document)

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


# https://github.com/python-openxml/python-docx/issues/25#issuecomment-400787031
def list_number(doc, par, prev=None, level=None, num=True):
    """
    Makes a paragraph into a list item with a specific level and
    optional restart.

    An attempt will be made to retreive an abstract numbering style that
    corresponds to the style of the paragraph. If that is not possible,
    the default numbering or bullet style will be used based on the
    ``num`` parameter.

    Parameters
    ----------
    doc : docx.document.Document
        The document to add the list into.
    par : docx.paragraph.Paragraph
        The paragraph to turn into a list item.
    prev : docx.paragraph.Paragraph or None
        The previous paragraph in the list. If specified, the numbering
        and styles will be taken as a continuation of this paragraph.
        If omitted, a new numbering scheme will be started.
    level : int or None
        The level of the paragraph within the outline. If ``prev`` is
        set, defaults to the same level as in ``prev``. Otherwise,
        defaults to zero.
    num : bool
        If ``prev`` is :py:obj:`None` and the style of the paragraph
        does not correspond to an existing numbering style, this will
        determine wether or not the list will be numbered or bulleted.
        The result is not guaranteed, but is fairly safe for most Word
        templates.
    """
    xpath_options = {
        True: {"single": "count(w:lvl)=1 and ", "level": 0},
        False: {"single": "", "level": level},
    }

    def style_xpath(prefer_single=True):
        """
        The style comes from the outer-scope variable ``par.style.name``.
        """
        style = par.style.style_id
        return (
            "w:abstractNum["
            '{single}w:lvl[@w:ilvl="{level}"]/w:pStyle[@w:val="{style}"]'
            "]/@w:abstractNumId"
        ).format(style=style, **xpath_options[prefer_single])

    def type_xpath(prefer_single=True):
        """
        The type is from the outer-scope variable ``num``.
        """
        type = "decimal" if num else "bullet"
        return (
            "w:abstractNum["
            '{single}w:lvl[@w:ilvl="{level}"]/w:numFmt[@w:val="{type}"]'
            "]/@w:abstractNumId"
        ).format(type=type, **xpath_options[prefer_single])

    def get_abstract_id():
        """
        Select as follows:

            1. Match single-level by style (get min ID)
            2. Match exact style and level (get min ID)
            3. Match single-level decimal/bullet types (get min ID)
            4. Match decimal/bullet in requested level (get min ID)
            3. 0
        """
        for fn in (style_xpath, type_xpath):
            for prefer_single in (True, False):
                xpath = fn(prefer_single)
                ids = numbering.xpath(xpath)
                if ids:
                    return min(int(x) for x in ids)
        return 0

    if (
        prev is None
        or prev._p.pPr is None
        or prev._p.pPr.numPr is None
        or prev._p.pPr.numPr.numId is None
    ):
        if level is None:
            level = 0
        numbering = doc.part.numbering_part.numbering_definitions._numbering
        # Compute the abstract ID first by style, then by num
        anum = get_abstract_id()
        # Set the concrete numbering based on the abstract numbering ID
        num = numbering.add_num(anum)
        # Make sure to override the abstract continuation property
        num.add_lvlOverride(ilvl=level).add_startOverride(1)
        # Extract the newly-allocated concrete numbering ID
        num = num.numId
    else:
        if level is None:
            level = prev._p.pPr.numPr.ilvl.val
        # Get the previous concrete numbering ID
        num = prev._p.pPr.numPr.numId.val
    par._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = num
    par._p.get_or_add_pPr().get_or_add_numPr().get_or_add_ilvl().val = level


# Add summary list items

p1 = document.add_paragraph("Information and referral.", style="List Bullet")
p2 = document.add_paragraph("Independent living skills training.", style="List Bullet")
p3 = document.add_paragraph("Peer counseling.", style="List Bullet")
p4 = document.add_paragraph("Individual and systems advocacy.", style="List Bullet")
p5 = document.add_paragraph("Services that:", style="List Bullet")

list_number(doc=document, par=p1, prev=None, level=0, num=False)
list_number(doc=document, par=p2, prev=p1, level=0, num=False)
list_number(doc=document, par=p3, prev=p2, level=0, num=False)
list_number(doc=document, par=p4, prev=p3, level=0, num=False)
list_number(doc=document, par=p5, prev=p4, level=0, num=False)

p6 = document.add_paragraph(
    "Help people transition from nursing homes and other facilities to the community.",
    style="List Bullet 2",
)
p7 = document.add_paragraph(
    "Assist those at risk of entering facilities.", style="List Bullet 2"
)
p8 = document.add_paragraph(
    "Help youth transition to postsecondary life.", style="List Bullet 2"
)

list_number(doc=document, par=p6, prev=p5, level=1, num=False)
list_number(doc=document, par=p7, prev=p6, level=1, num=False)
list_number(doc=document, par=p8, prev=p7, level=1, num=False)

## Contacts and Support


def add_hyperlink(paragraph, url, text):
    """
    A function that places a hyperlink within a paragraph object.

    :param paragraph: The paragraph we are adding the hyperlink to.
    :param url: A string containing the required url
    :param text: The text displayed for the url
    :return: The hyperlink object
    """

    # This gets access to the document.xml.rels file and gets a new relation id value
    part = paragraph.part
    r_id = part.relate_to(
        url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True
    )

    # Create the w:hyperlink tag and add needed values
    hyperlink = docx.oxml.shared.OxmlElement("w:hyperlink")
    hyperlink.set(
        docx.oxml.shared.qn("r:id"),
        r_id,
    )

    # Create a w:r element
    new_run = docx.oxml.shared.OxmlElement("w:r")

    # Create a new w:rPr element
    rPr = docx.oxml.shared.OxmlElement("w:rPr")

    # Apply the "Hyperlink" character style
    rStyle = docx.oxml.shared.OxmlElement("w:rStyle")
    rStyle.set(docx.oxml.shared.qn("w:val"), "Hyperlink")
    rPr.append(rStyle)

    # Join all the xml elements together add add the required text to the w:r element
    new_run.append(rPr)
    new_run.text = text
    hyperlink.append(new_run)

    paragraph._p.append(hyperlink)

    return hyperlink


style_name = "Emphasis A"
emphasis_style = document.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)

# Modify font properties
emphasis_style.font.name = "Franklin Gothic Demi Cond"
emphasis_style.font.bold = True
emphasis_style.font.color.rgb = RGBColor(24, 83, 148)
emphasis_style.quick_style = True  # Make it appear in UI


# Apply black border to the table
def set_table_border(table):
    tbl = table._element  # Get the XML element of the table
    tblPr = tbl.find(qn("w:tblPr"))  # Find table properties
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.append(tblPr)

    tblBorders = OxmlElement("w:tblBorders")  # Define border properties
    for border_name in [
        "w:top",
        "w:left",
        "w:bottom",
        "w:right",
        "w:insideH",
        "w:insideV",
    ]:
        border = OxmlElement(border_name)
        border.set(qn("w:val"), "single")  # Single-line border
        border.set(qn("w:sz"), "4")  # Border size (1px equivalent)
        border.set(qn("w:space"), "0")  # No extra spacing
        border.set(qn("w:color"), "000000")  # Black color
        tblBorders.append(border)

    tblPr.append(tblBorders)


# CONTACTS AND SUPPORT
table = document.add_table(rows=1, cols=1)
set_table_border(table)
cell = table.cell(0, 0)
# Remove the default empty paragraph
cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)

p = cell.add_paragraph("Have questions?")
p.style = emphasis_style

p = cell.add_paragraph("See ")
hyperlink = add_hyperlink(p, "http://www.google.com", "Contacts & Support")
p.add_run("!")

document.add_paragraph("")

# KEY FACTS

# HEADING 2

heading_3_style = document.styles["Heading 3"]
heading_3_style.base_style = heading_2_style  # Inherit from Heading 1

# Modify font properties
font_3 = heading_3_style.font

rFonts = heading_3_style.element.rPr.rFonts
rFonts.set(qn("w:asciiTheme"), "Franklin Gothic Demi Cond")

font_3.name = None
font_3.size = Pt(18)
font_3.color.rgb = None

table = document.add_table(rows=1, cols=1)
set_table_border(table)
cell = table.cell(0, 0)
# Remove the default empty paragraph
cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)


# Add Heading 3 for "Key Facts"
heading = cell.add_paragraph("Key Facts")
heading.style = document.styles["Heading 3"]

# Define the key-value pairs
key_values = [
    ("Opportunity name", "Centers for Independent Living Competition – Kansas"),
    ("Opportunity number", "HHS-2025-ACL-AOD-IL-0017"),
    ("Announcement type", "New"),
    ("Federal Assistance Listing", "93.432"),
    (
        "Statutory authority number",
        "[29 U.S.C. Section 796f-1](https://www.govinfo.gov/content/pkg/USCODE-2022-title29/html/USCODE-2022-title29-chap16-subchapVII-partA-subpart3-sec796f-1.htm); Section 711 and Section 722 of the Rehabilitation Act of 1973, as amended",
    ),
]

# Add each key-value pair to the cell
for key, value in key_values:
    p = cell.add_paragraph()
    run = p.add_run(f"{key}: ")  # Add bold label
    run.bold = True

    # Check if it includes a hyperlink a hyperlink
    if value.startswith("[") and "](" in value:
        before_link, after_link = value.split("](", 1)
        link_text = before_link[1:]  # Remove the starting '['
        link_url, remaining_text = after_link.split(")", 1)

        add_hyperlink(p, link_url, link_text)  # Add hyperlink
        p.add_run(remaining_text)  # Add the remaining text
    else:
        p.add_run(value)  # Regular text

# p.add_run("bold").bold = True
# p.add_run(" and some ")
# p.add_run("italic.").italic = True

document.add_heading("Heading, level 1", level=1)

document.add_paragraph("first item in unordered list", style="List Bullet")
# document.add_paragraph("first item in ordered list", style="List Number")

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
