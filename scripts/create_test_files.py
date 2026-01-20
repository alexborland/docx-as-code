#!/usr/bin/env python3
"""
Create test DOCX files with various features for round-trip testing.
"""

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from pathlib import Path

SAMPLES_DIR = Path(__file__).parent.parent / "samples"


def create_simple_text():
    """Create a simple document with basic text and formatting."""
    doc = Document()

    # Title
    doc.add_heading("Simple Text Document", 0)

    # Basic paragraphs
    doc.add_paragraph("This is a simple paragraph with no special formatting.")

    # Paragraph with inline formatting
    p = doc.add_paragraph()
    p.add_run("This paragraph has ")
    p.add_run("bold text").bold = True
    p.add_run(", ")
    p.add_run("italic text").italic = True
    p.add_run(", and ")
    run = p.add_run("bold italic text")
    run.bold = True
    run.italic = True
    p.add_run(".")

    # Paragraph with underline and color
    p = doc.add_paragraph()
    p.add_run("This text is ")
    run = p.add_run("underlined")
    run.underline = True
    p.add_run(" and this is ")
    run = p.add_run("red colored")
    run.font.color.rgb = RGBColor(255, 0, 0)
    p.add_run(".")

    doc.save(SAMPLES_DIR / "test-simple-text.docx")
    print("Created: test-simple-text.docx")


def create_headings_doc():
    """Create a document with multiple heading levels."""
    doc = Document()

    doc.add_heading("Document with Headings", 0)
    doc.add_paragraph("This document demonstrates heading levels.")

    doc.add_heading("Heading Level 1", 1)
    doc.add_paragraph("Content under heading 1.")

    doc.add_heading("Heading Level 2", 2)
    doc.add_paragraph("Content under heading 2.")

    doc.add_heading("Heading Level 3", 3)
    doc.add_paragraph("Content under heading 3.")

    doc.add_heading("Another Level 1 Section", 1)
    doc.add_paragraph("More content here.")

    doc.add_heading("Sub-section", 2)
    doc.add_paragraph("Sub-section content.")

    doc.save(SAMPLES_DIR / "test-headings.docx")
    print("Created: test-headings.docx")


def create_tables_doc():
    """Create a document with various table styles."""
    doc = Document()

    doc.add_heading("Document with Tables", 0)

    # Simple table
    doc.add_heading("Simple 3x3 Table", 1)
    table = doc.add_table(rows=3, cols=3)
    table.style = 'Table Grid'

    for i, row in enumerate(table.rows):
        for j, cell in enumerate(row.cells):
            cell.text = f"Row {i+1}, Col {j+1}"

    doc.add_paragraph()  # Spacer

    # Table with header row
    doc.add_heading("Table with Header", 1)
    table = doc.add_table(rows=4, cols=3)
    table.style = 'Table Grid'

    # Header row
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Name"
    hdr_cells[1].text = "Department"
    hdr_cells[2].text = "Salary"

    # Make header bold
    for cell in hdr_cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True

    # Data rows
    data = [
        ("Alice", "Engineering", "$120,000"),
        ("Bob", "Marketing", "$95,000"),
        ("Charlie", "Sales", "$85,000"),
    ]

    for i, (name, dept, salary) in enumerate(data):
        row_cells = table.rows[i + 1].cells
        row_cells[0].text = name
        row_cells[1].text = dept
        row_cells[2].text = salary

    doc.save(SAMPLES_DIR / "test-tables.docx")
    print("Created: test-tables.docx")


def create_lists_doc():
    """Create a document with bullet and numbered lists."""
    doc = Document()

    doc.add_heading("Document with Lists", 0)

    # Bullet list
    doc.add_heading("Bullet List", 1)
    for item in ["First item", "Second item", "Third item"]:
        doc.add_paragraph(item, style='List Bullet')

    doc.add_paragraph()  # Spacer

    # Numbered list
    doc.add_heading("Numbered List", 1)
    for item in ["Step one", "Step two", "Step three"]:
        doc.add_paragraph(item, style='List Number')

    doc.add_paragraph()  # Spacer

    # Nested list (simulated with indentation)
    doc.add_heading("Mixed Content", 1)
    doc.add_paragraph("Introduction paragraph before the list.")
    doc.add_paragraph("Main point one", style='List Bullet')
    doc.add_paragraph("Main point two", style='List Bullet')
    doc.add_paragraph("Main point three", style='List Bullet')
    doc.add_paragraph("Conclusion paragraph after the list.")

    doc.save(SAMPLES_DIR / "test-lists.docx")
    print("Created: test-lists.docx")


def create_headers_footers_doc():
    """Create a document with headers and footers."""
    doc = Document()

    # Access the section
    section = doc.sections[0]

    # Add header
    header = section.header
    header_para = header.paragraphs[0]
    header_para.text = "Document Header - Company Name"
    header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Add footer
    footer = section.footer
    footer_para = footer.paragraphs[0]
    footer_para.text = "Page Footer - Confidential"
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Document content
    doc.add_heading("Document with Header and Footer", 0)

    for i in range(3):
        doc.add_heading(f"Section {i + 1}", 1)
        doc.add_paragraph(
            "Lorem ipsum dolor sit amet, consectetur adipiscing elit. "
            "Sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. "
            "Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris."
        )
        doc.add_paragraph(
            "Duis aute irure dolor in reprehenderit in voluptate velit esse "
            "cillum dolore eu fugiat nulla pariatur. Excepteur sint occaecat "
            "cupidatat non proident, sunt in culpa qui officia deserunt mollit."
        )

    doc.save(SAMPLES_DIR / "test-headers-footers.docx")
    print("Created: test-headers-footers.docx")


def create_fonts_styles_doc():
    """Create a document with various fonts and text sizes."""
    doc = Document()

    doc.add_heading("Font and Style Variations", 0)

    # Different font sizes
    doc.add_heading("Font Sizes", 1)
    for size in [8, 10, 12, 14, 16, 18, 24]:
        p = doc.add_paragraph()
        run = p.add_run(f"This text is {size} point")
        run.font.size = Pt(size)

    # Different fonts
    doc.add_heading("Different Fonts", 1)
    fonts = ["Arial", "Times New Roman", "Courier New", "Calibri", "Georgia"]
    for font_name in fonts:
        p = doc.add_paragraph()
        run = p.add_run(f"This text uses {font_name} font")
        run.font.name = font_name

    # Text colors
    doc.add_heading("Text Colors", 1)
    colors = [
        ("Red", RGBColor(255, 0, 0)),
        ("Green", RGBColor(0, 128, 0)),
        ("Blue", RGBColor(0, 0, 255)),
        ("Orange", RGBColor(255, 165, 0)),
        ("Purple", RGBColor(128, 0, 128)),
    ]
    for name, color in colors:
        p = doc.add_paragraph()
        run = p.add_run(f"This text is {name}")
        run.font.color.rgb = color

    doc.save(SAMPLES_DIR / "test-fonts-styles.docx")
    print("Created: test-fonts-styles.docx")


def create_comprehensive_doc():
    """Create a comprehensive document with multiple features."""
    doc = Document()

    # Set up header/footer
    section = doc.sections[0]
    header = section.header
    header_para = header.paragraphs[0]
    header_para.text = "Quarterly Report - Q4 2024"
    header_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    footer = section.footer
    footer_para = footer.paragraphs[0]
    footer_para.text = "Internal Use Only"
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Title
    title = doc.add_heading("Comprehensive Test Document", 0)

    # Subtitle/intro
    intro = doc.add_paragraph()
    intro.add_run("Executive Summary").bold = True
    intro.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(
        "This document demonstrates various DOCX features including formatted text, "
        "tables, lists, headers, footers, and multiple font styles."
    )

    # Section 1: Text formatting
    doc.add_heading("Text Formatting Examples", 1)

    p = doc.add_paragraph()
    p.add_run("This paragraph showcases ")
    p.add_run("bold").bold = True
    p.add_run(", ")
    p.add_run("italic").italic = True
    p.add_run(", ")
    run = p.add_run("underlined")
    run.underline = True
    p.add_run(", and ")
    run = p.add_run("colored")
    run.font.color.rgb = RGBColor(0, 100, 200)
    p.add_run(" text in a single paragraph.")

    # Section 2: Table
    doc.add_heading("Data Table", 1)

    table = doc.add_table(rows=5, cols=4)
    table.style = 'Table Grid'

    # Header
    headers = ["Product", "Q1", "Q2", "Q3"]
    for i, header_text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = header_text
        for para in cell.paragraphs:
            for run in para.runs:
                run.bold = True

    # Data
    data = [
        ("Widget A", "$10,000", "$12,000", "$15,000"),
        ("Widget B", "$8,000", "$9,500", "$11,000"),
        ("Service X", "$5,000", "$5,500", "$6,000"),
        ("Service Y", "$3,000", "$3,200", "$3,500"),
    ]

    for row_idx, row_data in enumerate(data):
        for col_idx, value in enumerate(row_data):
            table.rows[row_idx + 1].cells[col_idx].text = value

    doc.add_paragraph()  # Spacer

    # Section 3: Lists
    doc.add_heading("Key Findings", 1)

    findings = [
        "Revenue increased 15% year-over-year",
        "Customer satisfaction score improved to 4.5/5",
        "New product launch exceeded expectations",
        "Operating costs reduced by 8%",
    ]

    for finding in findings:
        doc.add_paragraph(finding, style='List Bullet')

    # Section 4: Recommendations
    doc.add_heading("Recommendations", 1)

    doc.add_paragraph(
        "Based on our analysis, we recommend the following actions:"
    )

    recommendations = [
        "Increase marketing budget for Widget A",
        "Expand Service X to new markets",
        "Continue cost optimization initiatives",
    ]

    for rec in recommendations:
        doc.add_paragraph(rec, style='List Number')

    # Conclusion
    doc.add_heading("Conclusion", 1)

    p = doc.add_paragraph()
    p.add_run(
        "This document serves as a comprehensive test case for the DOCX round-trip "
        "functionality. All visual elements should be preserved through the "
        "decompose and compile cycle."
    )

    doc.save(SAMPLES_DIR / "test-comprehensive.docx")
    print("Created: test-comprehensive.docx")


if __name__ == "__main__":
    SAMPLES_DIR.mkdir(exist_ok=True)

    print("Creating test DOCX files...")
    print("-" * 40)

    create_simple_text()
    create_headings_doc()
    create_tables_doc()
    create_lists_doc()
    create_headers_footers_doc()
    create_fonts_styles_doc()
    create_comprehensive_doc()

    print("-" * 40)
    print("Done! Test files created in samples/")
