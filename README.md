# md2docx

Convert Markdown files to clean, readable Word documents.

Markdown is great for writing, but not everyone reads it that way. Send a `.md` file to a colleague or a manager and they see raw formatting characters, pipe-delimited tables, and triple backticks. **md2docx** turns Markdown into a professionally formatted `.docx` that anyone can open and read.

## What it handles

- **Headings** (H1–H4) with styled hierarchy
- **Bold**, *italic*, and `inline code` formatting
- **Code blocks** with monospace font and gray background
- **Tables** with styled headers and alternating row shading
- **Bullet lists** and **numbered lists** with nested indentation
- **Horizontal rules** as subtle dividers

## Install

```bash
pip install python-docx
```

Then clone this repo or just grab `md2docx.py`.

## Usage

```bash
# Convert a file (output defaults to same name with .docx extension)
python md2docx.py README.md

# Specify output path
python md2docx.py notes.md -o notes_formatted.docx
```

## Use as a library

```python
from md2docx import parse_markdown, build_docx

md_text = parse_markdown("my_document.md")
build_docx(md_text, "my_document.docx")
```

## Why not pandoc?

Pandoc is powerful but produces plain-looking documents by default. Getting good-looking output requires custom reference templates and filters. md2docx produces clean, styled output with zero configuration — dark header rows in tables, alternating row shading, proper code formatting, and consistent typography out of the box.

## License

MIT
