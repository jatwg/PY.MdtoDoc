"""
Markdown to Word Document Converter

This script converts Markdown files (.md) to Word documents (.docx)
with proper styling and formatting.
"""

import re
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import markdown
from bs4 import BeautifulSoup


class MarkdownToDocxConverter:
    """Converts Markdown files to formatted Word documents."""
    
    def __init__(self, markdown_file):
        """
        Initialize the converter.
        
        Args:
            markdown_file (str): Path to the markdown file
        """
        self.markdown_file = Path(markdown_file)
        self.document = Document()
        self._setup_styles()
        self.in_table = False
        self.table_rows = []
    
    def _setup_styles(self):
        """Set up custom styles for the document."""
        styles = self.document.styles
        
        # Configure heading styles
        for i in range(1, 7):
            heading_style = styles[f'Heading {i}']
            heading_style.font.bold = True
            heading_style.font.color.rgb = RGBColor(0, 0, 0)
            
            # Set different sizes for different heading levels
            sizes = {1: 24, 2: 20, 3: 16, 4: 14, 5: 12, 6: 11}
            heading_style.font.size = Pt(sizes[i])
    
    def _add_horizontal_rule(self):
        """Add a horizontal rule to the document."""
        p = self.document.add_paragraph()
        pPr = p._element.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '6')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), 'auto')
        pBdr.append(bottom)
        pPr.append(pBdr)
    
    def _parse_inline_formatting(self, text, paragraph):
        """
        Parse inline Markdown formatting (bold, italic, code, links).
        
        Args:
            text (str): Text with inline markdown
            paragraph: docx paragraph object
        """
        # Pattern to match bold, italic, code, and links
        pattern = r'(\*\*\*|___|\*\*|__|_|\*|`|!?\[([^\]]+)\]\(([^\)]+)\))'
        
        parts = re.split(pattern, text)
        
        i = 0
        bold = False
        italic = False
        code = False
        
        while i < len(parts):
            part = parts[i]
            
            if part in ['***', '___']:
                bold = not bold
                italic = not italic
            elif part in ['**', '__']:
                bold = not bold
            elif part in ['_', '*']:
                italic = not italic
            elif part == '`':
                code = not code
            elif part and part.startswith('[') and i + 2 < len(parts):
                # Link handling
                link_text = parts[i + 1] if i + 1 < len(parts) else ''
                link_url = parts[i + 2] if i + 2 < len(parts) else ''
                if link_text:
                    run = paragraph.add_run(link_text)
                    run.font.color.rgb = RGBColor(0, 0, 255)
                    run.font.underline = True
                i += 2
            elif part and not re.match(pattern, part):
                # Regular text
                run = paragraph.add_run(part)
                run.bold = bold
                run.italic = italic
                if code:
                    run.font.name = 'Courier New'
                    run.font.size = Pt(10)
                    run.font.color.rgb = RGBColor(199, 37, 78)
            
            i += 1
    
    def _process_markdown_line(self, line):
        """
        Process a single line of markdown and add it to the document.
        
        Args:
            line (str): A line of markdown text
        """
        line = line.rstrip()
        
        # Skip empty lines
        if not line:
            self.document.add_paragraph()
            return
        
        # Horizontal rule
        if re.match(r'^(\*\*\*|---|___)$', line):
            self._add_horizontal_rule()
            return
        
        # Headers (# ## ### etc.)
        header_match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if header_match:
            level = len(header_match.group(1))
            text = header_match.group(2)
            heading = self.document.add_heading(level=level)
            self._parse_inline_formatting(text, heading)
            return
        
        # Unordered list
        list_match = re.match(r'^[\*\-\+]\s+(.+)$', line)
        if list_match:
            text = list_match.group(1)
            p = self.document.add_paragraph(style='List Bullet')
            self._parse_inline_formatting(text, p)
            return
        
        # Ordered list
        ordered_match = re.match(r'^\d+\.\s+(.+)$', line)
        if ordered_match:
            text = ordered_match.group(1)
            p = self.document.add_paragraph(style='List Number')
            self._parse_inline_formatting(text, p)
            return
        
        # Block quote
        if line.startswith('>'):
            text = line.lstrip('>').strip()
            p = self.document.add_paragraph()
            p.style = 'Quote'
            self._parse_inline_formatting(text, p)
            return
        
        # Code block delimiter
        if line.startswith('```'):
            return  # Handle code blocks separately
        
        # Regular paragraph
        p = self.document.add_paragraph()
        self._parse_inline_formatting(line, p)
    
    def _process_code_block(self, lines, start_idx):
        """
        Process a code block starting at the given index.
        
        Args:
            lines (list): All lines in the document
            start_idx (int): Index where code block starts
            
        Returns:
            int: Index after the code block ends
        """
        i = start_idx + 1
        code_lines = []
        
        while i < len(lines) and not lines[i].startswith('```'):
            code_lines.append(lines[i])
            i += 1
        
        # Add code block to document
        code_text = '\n'.join(code_lines)
        p = self.document.add_paragraph(code_text)
        p.style = 'No Spacing'
        
        for run in p.runs:
            run.font.name = 'Courier New'
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add light gray background
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), 'F5F5F5')
        p._element.get_or_add_pPr().append(shading_elm)
        
        return i + 1
    
    def _is_table_row(self, line):
        """
        Check if a line is a markdown table row.
        
        Args:
            line (str): Line to check
            
        Returns:
            bool: True if line is a table row
        """
        return '|' in line and line.strip().startswith('|') or (line.count('|') >= 2)
    
    def _is_table_separator(self, line):
        """
        Check if a line is a markdown table separator.
        
        Args:
            line (str): Line to check
            
        Returns:
            bool: True if line is a table separator (e.g., |---|---|)
        """
        stripped = line.strip()
        if '|' not in stripped:
            return False
        
        # Remove pipes and check if remaining content is only dashes, colons, and spaces
        content = stripped.replace('|', '').strip()
        return bool(re.match(r'^[:\-\s]+$', content)) and '-' in content
    
    def _parse_table_row(self, line):
        """
        Parse a markdown table row into cells.
        
        Args:
            line (str): Table row line
            
        Returns:
            list: List of cell contents
        """
        # Remove leading/trailing pipes and split
        line = line.strip()
        if line.startswith('|'):
            line = line[1:]
        if line.endswith('|'):
            line = line[:-1]
        
        cells = [cell.strip() for cell in line.split('|')]
        return cells
    
    def _add_table_to_document(self):
        """
        Add the accumulated table rows to the document.
        """
        if not self.table_rows or len(self.table_rows) < 2:
            return
        
        # First row is header, rest are data
        header_row = self.table_rows[0]
        data_rows = self.table_rows[1:]
        
        # Create table
        table = self.document.add_table(rows=len(self.table_rows), cols=len(header_row))
        table.style = 'Light Grid Accent 1'
        
        # Add header row with bold formatting
        for col_idx, cell_text in enumerate(header_row):
            cell = table.rows[0].cells[col_idx]
            paragraph = cell.paragraphs[0]
            run = paragraph.add_run(cell_text)
            run.bold = True
            
            # Header background color (light blue)
            shading_elm = OxmlElement('w:shd')
            shading_elm.set(qn('w:fill'), 'D9E2F3')
            cell._element.get_or_add_tcPr().append(shading_elm)
        
        # Add data rows
        for row_idx, row_data in enumerate(data_rows, start=1):
            for col_idx, cell_text in enumerate(row_data):
                if col_idx < len(table.rows[row_idx].cells):
                    cell = table.rows[row_idx].cells[col_idx]
                    cell.text = cell_text
        
        # Clear table buffer
        self.table_rows = []
        self.in_table = False
    
    def convert(self, output_file=None):
        """
        Convert the markdown file to a Word document.
        
        Args:
            output_file (str, optional): Path for output file. 
                                        Defaults to same name with .docx extension.
        """
        # Read markdown file
        with open(self.markdown_file, 'r', encoding='utf-8') as f:
            content = f.read()
        
        lines = content.split('\n')
        
        i = 0
        while i < len(lines):
            line = lines[i]
            
            # Handle code blocks
            if line.startswith('```'):
                # Finish any open table before code block
                if self.in_table:
                    self._add_table_to_document()
                i = self._process_code_block(lines, i)
            # Handle tables
            elif self._is_table_row(line):
                if self._is_table_separator(line):
                    # Skip separator line, but stay in table mode
                    i += 1
                    continue
                else:
                    # Parse table row
                    cells = self._parse_table_row(line)
                    self.table_rows.append(cells)
                    self.in_table = True
                    i += 1
            else:
                # If we were in a table and hit a non-table line, finish the table
                if self.in_table:
                    self._add_table_to_document()
                
                self._process_markdown_line(line)
                i += 1
        
        # Finish any remaining table at end of document
        if self.in_table:
            self._add_table_to_document()
        
        # Determine output filename
        if output_file is None:
            output_file = self.markdown_file.with_suffix('.docx')
        
        # Save document
        self.document.save(output_file)
        print(f"Document saved to: {output_file}")
        return output_file


def main():
    """Main function to run the converter from command line."""
    import sys
    
    if len(sys.argv) < 2:
        print("Usage: python md_to_docx.py <markdown_file.md> [output_file.docx]")
        print("\nExample:")
        print("  python md_to_docx.py README.md")
        print("  python md_to_docx.py input.md output.docx")
        sys.exit(1)
    
    markdown_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    
    # Check if input file exists
    if not Path(markdown_file).exists():
        print(f"Error: File '{markdown_file}' not found!")
        sys.exit(1)
    
    # Convert
    converter = MarkdownToDocxConverter(markdown_file)
    converter.convert(output_file)


if __name__ == "__main__":
    main()
