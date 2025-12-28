# docx-py

A small exploratory repo for working with Microsoft Word (`.docx`) files using python-docx.

This repo is not polished or production-ready. It exists to demonstrate and experiment with:

- Inspecting Word style configuration
- Generating `.docx` documents programmatically from a template
- Working around common `python-docx` limitations using XML

Note that several functions rely on direct XML manipulation, which is often required with `python-docx`, so expect rough edges.

This is not a "good copy" repo, so change whatever you want.

## Installation

This repo uses Poetry.

`poetry install`

Dependencies:

- Python 3.12+
- python-docx

## Usage

### Generate a demo document

To generate `demo.docx` from `template.docx`:

```
poetry run python docx_py/main.py
```

This will:

- Load `template.docx`
- Apply style customizations
- Add structured content (headings, lists, tables, links)
- Save the result as `demo.docx`

### Inspect styles in a document

To inspect the default styles in a new document:

```
poetry run python docx_py/styles.py
```

To inspect styles in an existing `.docx` file in the repo root:

```
poetry run python docx_py/styles.py template.docx
```

This prints style configuration (font, spacing, inheritance, etc.) to stdout.

## What’s in this repo

#### `docx_py/main.py`

A script showing the early stages of building a Content Guide Word document from a template.

It does the following:

- Loading a `.docx` template (`template.docx`)
- Modifying built-in styles (Heading 1 / 2 / 3, Normal)
- Creating lists with controlled numbering
- Adding tables with borders
- Adding external and internal hyperlinks
- Creating custom styles
- Working directly with Word XML when needed

Running this script generates `demo.docx`.

This file is intentionally verbose — it’s currently written "one script with all logic", not a library.

#### `docx_py/styles.py`

A small utility for inspecting style configuration in Word documents.
It prints properties (font, spacing, inheritance, etc.) for styles like Heading 1, making it easier to understand how a given `.docx` file is configured.

This is useful when:

- Reverse-engineering an existing Word template
- Comparing styles across documents
- Debugging why headings render differently than expected

I built this file for diagnosing issues with styling, so if you have issues with anything in `main.py`, you can extend this file to see what is in there.

#### `template.docx`

An empty Word document with predefined styles.
This follows the recommended python-docx workflow:
Start from a styled Word template, then modify and populate it programmatically.
