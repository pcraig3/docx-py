from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor
import zipfile
import os
from lxml import etree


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


def apply_list_styles(doc):
    """
    Applies custom styles to List Bullet, List Bullet 2, and List Bullet 3.
    """

    # List of styles we want to modify
    list_styles = ["List Bullet", "List Bullet 2", "List Bullet 3"]

    # Indentation levels (in inches)
    indent_levels = [0.25, 0.5, 0.75]  # Adjust indentation per level

    for i, style_name in enumerate(list_styles):
        try:
            style = doc.styles[style_name]
            print(f"✅ Modifying {style_name}...")

            # Modify font properties
            font = style.font
            font.name = "Calibri"  # Change font to preferred type
            font.size = Pt(11)  # Match Word's default list font size
            font.color.rgb = RGBColor(0, 0, 0)  # Black text
            font.bold = False

            # Modify paragraph properties (indentation, spacing)
            paragraph_format = style.paragraph_format
            paragraph_format.left_indent = Pt(
                indent_levels[i] * 72
            )  # Convert inches to pt
            paragraph_format.first_line_indent = Pt(-18)  # Hanging indent
            paragraph_format.space_before = Pt(6)
            paragraph_format.space_after = Pt(6)

            # Fix XML-based font theme issue (sometimes needed)
            rFonts = style.element.rPr.rFonts
            rFonts.set(qn("w:asciiTheme"), "Calibri")

        except KeyError:
            print(f"⚠️ Style '{style_name}' not found in the document.")

    print("🎯 List styles updated successfully.")


apply_list_styles(document)

# Add unordered list items
p1 = document.add_paragraph("First-level bullet", style="List Paragraph")
p2 = document.add_paragraph("Second-level bullet", style="List Paragraph")
p3 = document.add_paragraph("Third-level bullet", style="List Paragraph")
p4 = document.add_paragraph("First-level bullet (again)", style="List Paragraph")

list_number(doc=document, par=p1, prev=None, level=0, num=True)
list_number(doc=document, par=p2, prev=p1, level=1, num=True)
list_number(doc=document, par=p3, prev=p2, level=2, num=True)
list_number(doc=document, par=p4, prev=p3, level=0, num=True)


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


def extract_abstract_num_definitions(docx_path):
    """Extracts all <w:abstractNum> definitions from a Word document's numbering.xml."""
    with zipfile.ZipFile(docx_path, "r") as docx:
        # Extract numbering.xml
        with docx.open("word/numbering.xml") as numbering_xml:
            tree = etree.parse(numbering_xml)
            root = tree.getroot()

            # Find all <w:abstractNum> elements
            abstract_nums = root.findall(
                ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}abstractNum"
            )

            # Print or return the extracted abstractNum definitions
            for abstract_num in abstract_nums:
                print(etree.tostring(abstract_num, pretty_print=True).decode("utf-8"))


# def ensure_bullet_list_in_numbering(docx_path):
#     """Ensures abstractNumId=9 exists and numId=10 correctly references it inside numbering.xml."""

#     temp_docx_path = docx_path + "_temp.docx"  # Temporary file for safe modification

#     with zipfile.ZipFile(docx_path, "r") as docx:
#         # Read numbering.xml content
#         numbering_data = docx.read("word/numbering.xml")

#     # Parse XML and get root
#     root = etree.fromstring(numbering_data)

#     w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
#     ns = {"w": w_ns}

#     # Step 1: Check if abstractNumId=9 exists
#     abstract_num = root.find('.//w:abstractNum[@w:abstractNumId="9"]', namespaces=ns)

#     if abstract_num is None:
#         print("⚠️ abstractNumId=9 not found. Creating it manually...")

#         # Create a new <w:abstractNum> with correct bullet formatting
#         abstract_num = etree.Element(
#             etree.QName(w_ns, "abstractNum"), {etree.QName(w_ns, "abstractNumId"): "9"}
#         )

#         # Define three levels of bullets
#         for level, bullet in [(0, "o"), (1, "o"), (2, "")]:
#             lvl = etree.SubElement(
#                 abstract_num,
#                 etree.QName(w_ns, "lvl"),
#                 {etree.QName(w_ns, "ilvl"): str(level)},
#             )

#             etree.SubElement(
#                 lvl, etree.QName(w_ns, "numFmt"), {etree.QName(w_ns, "val"): "bullet"}
#             )
#             etree.SubElement(
#                 lvl, etree.QName(w_ns, "lvlText"), {etree.QName(w_ns, "val"): bullet}
#             )

#         # Append to numbering.xml
#         root.append(abstract_num)
#         print("✅ Created abstractNumId=9 with bullet formatting.")

#     else:
#         print("✅ abstractNumId=9 already exists.")

#     # Step 2: Ensure numId=10 references abstractNumId=9
#     num_element = root.find('.//w:num[@w:numId="10"]', namespaces=ns)

#     if num_element is not None:
#         abstract_num_id = num_element.find(".//w:abstractNumId", namespaces=ns)
#         if abstract_num_id is not None:
#             abstract_num_id.set(etree.QName(w_ns, "val"), "9")
#             print("✅ Updated numId=10 to reference abstractNumId=9 (bullets).")
#         else:
#             print("⚠️ No <w:abstractNumId> found inside numId=10.")
#     else:
#         print("❌ numId=10 not found in numbering.xml.")

#     # Convert XML back to string
#     modified_numbering_xml = etree.tostring(
#         root, pretty_print=True, xml_declaration=True, encoding="UTF-8"
#     )

#     # Step 3: Overwrite the .docx file with the modified numbering.xml
#     with zipfile.ZipFile(docx_path, "r") as docx:
#         with zipfile.ZipFile(temp_docx_path, "w") as modified_docx:
#             for item in docx.infolist():
#                 with docx.open(item.filename) as source:
#                     if item.filename == "word/numbering.xml":
#                         modified_docx.writestr(item.filename, modified_numbering_xml)
#                     else:
#                         modified_docx.writestr(item.filename, source.read())

#     # Replace the original file with the modified one
#     os.replace(temp_docx_path, docx_path)
#     print(f"✅ Successfully updated {docx_path} in place.")


# # Replace with the path to your .docx file
# docx_path = "demo.docx"
# ensure_bullet_list_in_numbering(docx_path)
