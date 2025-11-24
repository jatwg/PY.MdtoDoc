# Markdown to Word Document Converter

A Python utility that converts Markdown files (.md) to Word documents (.docx) with proper styling and formatting.

## Features

- **Headings**: Converts all heading levels (H1-H6) with appropriate sizing
- **Text Formatting**: Supports bold, italic, and combined formatting
- **Lists**: Handles both ordered and unordered lists
- **Tables**: Converts Markdown tables to formatted Word tables with styled headers
- **Code Blocks**: Formats code blocks with monospace font and gray background
- **Inline Code**: Formats inline code with distinct styling
- **Links**: Preserves hyperlinks with blue, underlined text
- **Block Quotes**: Converts markdown quotes to Word quote style
- **Horizontal Rules**: Adds horizontal lines for separators

## Installation

1. Install the required dependencies:

```bash
pip install -r requirements.txt
```

## Usage

### Command Line

Convert a markdown file to a Word document:

```bash
python md_to_docx.py input.md
```

Specify a custom output filename:

```bash
python md_to_docx.py input.md output.docx
```

### As a Python Module

```python
from md_to_docx import MarkdownToDocxConverter

# Create converter instance
converter = MarkdownToDocxConverter('input.md')

# Convert to Word document
converter.convert('output.docx')
```

## Example

Given a markdown file with this content:

```markdown
# Main Title

This is a paragraph with **bold** and *italic* text.

## Subheading

- Item 1
- Item 2
- Item 3

### Data Table

| Name | Age | City |
|------|-----|------|
| John | 30 | New York |
| Jane | 25 | London |

### Code Example

```python
def hello_world():
    print("Hello, World!")
```

Links work too: [GitHub](https://github.com)
```

The program will generate a properly formatted Word document with all styling preserved, including formatted tables with styled headers.

## Requirements

- Python 3.7+
- python-docx
- markdown
- beautifulsoup4

## License

This project is open source and available for personal and commercial use.
