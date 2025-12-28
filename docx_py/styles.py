from __future__ import annotations

import sys
from pathlib import Path
from typing import Optional

from docx import Document
from docx.document import Document as DocxDocument


# --- Path fix ONLY when run as a script ---
if __name__ == "__main__" and __package__ is None:
    # Add project root so absolute imports work
    project_root = Path(__file__).resolve().parents[1]
    sys.path.insert(0, str(project_root))


def load_document(filename: Optional[str] = None) -> DocxDocument:
    """
    Load a .docx document.

    If filename is None, create a new document.
    Otherwise load the file from the project root.
    """
    if not filename:
        return Document()

    path = Path(filename)

    if not path.is_absolute():
        project_root = Path(__file__).resolve().parents[1]
        path = project_root / path

    if not path.exists():
        raise FileNotFoundError(f"Could not find .docx file at: {path}")

    if path.suffix.lower() != ".docx":
        raise ValueError(f"Expected a .docx file, got: {path.name}")

    return Document(str(path))


def print_document_style_properties(doc: DocxDocument) -> None:
    style = doc.styles["Heading 1"]

    print("=== Heading 1 Style Properties ===\n")

    font = style.font
    print(f"Font Name: {font.name}")
    print(f"Font Size: {font.size.pt if font.size else 'Default'} pt")
    print(
        f"Font Color: {font.color.rgb if font.color and font.color.rgb else 'Default'}"
    )
    print(f"Bold: {font.bold}")
    print(f"Italic: {font.italic}")
    print(f"Underline: {font.underline}")

    paragraph_format = style.paragraph_format
    print("\n--- Paragraph Formatting ---")
    print(f"Alignment: {paragraph_format.alignment}")
    print(
        f"Space Before: {paragraph_format.space_before.pt if paragraph_format.space_before else 'Default'} pt"
    )
    print(
        f"Space After: {paragraph_format.space_after.pt if paragraph_format.space_after else 'Default'} pt"
    )
    print(f"Keep with Next: {paragraph_format.keep_with_next}")
    print(f"Keep Lines Together: {paragraph_format.keep_together}")

    print("\n--- Style Behavior ---")
    print(f"Hidden: {style.hidden}")
    print(f"Quick Style: {style.quick_style}")
    print(
        f"Next Paragraph Style: {style.next_paragraph_style.name if style.next_paragraph_style else 'None'}"
    )


def main(argv: Optional[list[str]] = None) -> int:
    import sys

    args = sys.argv[1:] if argv is None else argv
    filename = args[0] if args else None

    doc = load_document(filename)
    print_document_style_properties(doc)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
