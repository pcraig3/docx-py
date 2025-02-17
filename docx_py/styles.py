from docx import Document


def print_heading1_properties(doc):
    """Prints all properties of the 'Heading 1' style in the document."""

    style = doc.styles["Heading 1"]

    print("=== Heading 1 Style Properties ===\n")

    # Font properties
    font = style.font
    print(f"Font Name: {font.name}")
    print(f"Font Size: {font.size.pt if font.size else 'Default'} pt")
    print(
        f"Font Color: {font.color.rgb if font.color and font.color.rgb else 'Default'}"
    )
    print(f"Bold: {font.bold}")
    print(f"Italic: {font.italic}")
    print(f"Underline: {font.underline}")

    # Paragraph formatting properties
    paragraph_format = style.paragraph_format
    print("\n--- Paragraph Formatting ---")
    print(f"Alignment: {paragraph_format.alignment}")
    print(
        f"Space Before: {paragraph_format.space_before.pt if paragraph_format.space_before else 'Default'} pt"
    )
    print(
        f"Space After: {paragraph_format.space_after.pt if paragraph_format.space_after else 'Default'} pt"
    )
    print(
        f"Line Spacing: {paragraph_format.line_spacing.pt if paragraph_format.line_spacing else 'Default'} pt"
    )
    print(
        f"First Line Indent: {paragraph_format.first_line_indent.pt if paragraph_format.first_line_indent else 'Default'} pt"
    )
    print(
        f"Left Indent: {paragraph_format.left_indent.pt if paragraph_format.left_indent else 'Default'} pt"
    )
    print(
        f"Right Indent: {paragraph_format.right_indent.pt if paragraph_format.right_indent else 'Default'} pt"
    )
    print(f"Keep with Next: {paragraph_format.keep_with_next}")
    print(f"Keep Lines Together: {paragraph_format.keep_together}")

    # Style behavior properties
    print("\n--- Style Behavior ---")
    print(f"Priority: {getattr(style, 'priority', 'Not Supported')}")
    print(f"Hidden: {style.hidden}")
    print(f"Quick Style: {style.quick_style}")
    print(
        f"Next Paragraph Style: {style.next_paragraph_style.name if style.next_paragraph_style else 'None'}"
    )


# Load a document (or create a new one)
doc = Document()

# Print properties of Heading 1 style
print_heading1_properties(doc)
