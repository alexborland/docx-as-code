# docx-as-code

Define Word documents as YAML, with round-trip DOCX support.

## Overview

`docx-as-code` enables a "documents as code" workflow for Microsoft Word documents. Inspired by tools like [dbt](https://www.getdbt.com/) that transformed data engineering, this project aims to bring similar benefits to document generation:

- **Version control** - Track document changes in git, review diffs, collaborate
- **Reproducibility** - Same YAML input always produces the same DOCX output
- **Round-trip editing** - Decompose existing DOCX files to YAML, edit, and recompile
- **Data integration** (planned) - Insert query results directly into documents

## Installation

```bash
# From source
git clone https://github.com/YOUR_USERNAME/docx-as-code.git
cd docx-as-code
pip install -e .

# Or install dependencies directly
pip install lxml pyyaml
```

## Quick Start

### Decompose a DOCX to YAML

```bash
# Convert an existing Word document to YAML
docx-as-code decompose document.docx

# Or specify output path
docx-as-code decompose document.docx -o output.yaml
```

### Compile YAML to DOCX

```bash
# Convert YAML back to a Word document
docx-as-code compile document.yaml

# Or specify output path
docx-as-code compile document.yaml -o output.docx
```

### Test Round-Trip

```bash
# Verify a document survives decompose -> compile
docx-as-code roundtrip document.docx
```

## YAML Format

The YAML format preserves visual fidelity while being human-readable:

```yaml
docx_as_code_version: '0.1.0'

metadata:
  title: My Document
  author: John Doe

sections:
  - header:
      content:
        - type: paragraph
          text: "Company Name"
          alignment: center

    footer:
      content:
        - type: paragraph
          text: "Confidential"
          alignment: center

    content:
      - type: paragraph
        style: Title
        text: "Document Title"

      - type: paragraph
        text: "This is a simple paragraph."

      - type: paragraph
        runs:
          - text: "This has "
          - text: "bold"
            bold: true
          - text: " and "
          - text: "italic"
            italic: true
          - text: " text."

      - type: table
        properties:
          style: TableGrid
        rows:
          - cells:
              - text: "Name"
              - text: "Value"
          - cells:
              - text: "Item 1"
              - text: "$100"

    pageSetup:
      pageSize:
        width: '12240'
        height: '15840'
      margins:
        top: '1440'
        right: '1440'
        bottom: '1440'
        left: '1440'
```

## Features Supported

### Content Types
- Paragraphs with text and inline formatting
- Headings (all levels)
- Tables with borders, shading, and merged cells
- Lists (bullets and numbering)
- Headers and footers

### Formatting
- Bold, italic, underline, strikethrough
- Font family and size
- Text color and highlighting
- Paragraph alignment and spacing
- Character and paragraph styles

### Document Structure
- Multiple sections
- Page size and orientation
- Page margins
- Section-specific headers/footers

## Round-Trip Fidelity

The tool preserves "PDF-equivalent" fidelity - everything that would appear in a printed or PDF version of the document survives the round-trip:

**Preserved:**
- All text content and formatting
- Tables (structure, content, styling)
- Images (embedded)
- Headers and footers
- Page layout

**Not preserved:**
- Track changes / revision history
- Comments and annotations
- Form fields and macros
- SmartArt (simplified to text)

## Development

```bash
# Install development dependencies
pip install -e ".[dev]"

# Run round-trip tests
python scripts/test_roundtrip.py

# Create test files
python scripts/create_test_files.py
```

## Project Status

This is an early-stage proof of concept demonstrating that DOCX files can be:
1. Decomposed into human-readable YAML
2. Recompiled back to valid DOCX files
3. Maintain visual fidelity through the round-trip

### Roadmap

- **Phase 1** ✅ Round-trip core (decompose/compile)
- **Phase 2** - High-level authoring format (Markdown-style shortcuts)
- **Phase 3** - Query/data integration (SQL, Jinja templating)
- **Phase 4** - Advanced features (charts, TOC, images)
- **Phase 5** - CLI polish and developer experience

See [DOCX_AS_CODE_PLAN.md](../DOCX_AS_CODE_PLAN.md) for the full project plan.

## License

MIT License - see [LICENSE](LICENSE) for details.

## Acknowledgments

- Inspired by [dbt](https://www.getdbt.com/) and the "analytics as code" movement
- Built on the [OOXML specification](http://officeopenxml.com/)
- Uses [lxml](https://lxml.de/) for XML processing
