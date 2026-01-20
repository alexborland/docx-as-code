# DOCX-as-Code: Project Plan

## Project Vision

Create a tool that enables **documents as code** for the data warehousing and BI space, inspired by dbt's approach to data transformation. The goal is to define Word documents (DOCX) in a declarative YAML format with Jinja templating, enabling:

1. **Version-controlled documents** - Track changes in git, review diffs, collaborate
2. **Data-driven reports** - Insert query results (scalar values, tables) directly into documents
3. **Reproducible output** - Same inputs always produce the same document
4. **Round-trip editing** - Decompose existing DOCX files into YAML, edit, recompile

This addresses a gap in the BI tooling landscape where options like Crystal Reports are dated and Power BI Paginated Reports are limited.

---

## Target Formats (Future Scope)

While this plan focuses on DOCX, the long-term vision includes:
- **DOCX** (Word documents) - Phase 1 focus
- **PPTX** (PowerPoint presentations)
- **XLSX** (Excel spreadsheets)
- **PDF** (via DOCX conversion or direct generation)

---

## Understanding DOCX Internals

### Physical Structure

A `.docx` file is a ZIP archive containing XML files:

```
document.docx/
├── [Content_Types].xml          # Manifest of content types
├── _rels/.rels                  # Root relationships
├── docProps/
│   ├── core.xml                 # Metadata (title, author, dates)
│   └── app.xml                  # App-specific properties
└── word/
    ├── document.xml             # Main content (paragraphs, tables, etc.)
    ├── styles.xml               # Style definitions
    ├── numbering.xml            # List/bullet definitions
    ├── settings.xml             # Document settings
    ├── fontTable.xml            # Font declarations
    ├── _rels/document.xml.rels  # Links to images, headers, etc.
    ├── media/                   # Embedded images
    ├── header1.xml              # Headers (optional)
    └── footer1.xml              # Footers (optional)
```

### Content Model (WordprocessingML)

The core hierarchy is:

```
Document → Body → Paragraphs → Runs → Text
                → Tables → Rows → Cells → Paragraphs
```

**Key insight**: Formatting changes require new "runs" - you can't nest formatting. A sentence with bold and italic words becomes multiple runs:

```xml
<w:p>
  <w:r><w:t>Normal </w:t></w:r>
  <w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>
  <w:r><w:t> and </w:t></w:r>
  <w:r><w:rPr><w:i/></w:rPr><w:t>italic</w:t></w:r>
</w:p>
```

---

## Design Decisions

### Round-Trip Scope: "PDF Equivalent" Fidelity

The round-trip capability preserves everything that would appear in a PDF rendering of the document.

**In scope** (must survive round-trip):
- Text content and formatting (bold, italic, underline, fonts, sizes, colors)
- Paragraphs, headings, and styles
- Tables (structure, content, borders, shading, merged cells)
- Lists (bullets, numbering, nesting)
- Images (embedded)
- Headers and footers
- Page layout (margins, orientation, columns)
- Page breaks and section breaks

**Out of scope** (OK to lose):
- Track changes / revision history
- Comments and annotations
- Form fields and content controls
- Macros and VBA
- Custom XML parts
- Embedded OLE objects
- SmartArt (convert to static image or simplified structure)
- Advanced field codes (preserve result text, lose dynamic behavior)

### Query Integration

Support all approaches for maximum flexibility:
- **SQL files** (dbt-style) - Separate `.sql` files with Jinja, referenced by name
- **Inline SQL** - SQL embedded directly in the YAML document definition
- **Python functions** - Define data-fetching logic in Python, call from YAML

### Unified YAML Schema

One schema that works for both authoring and round-trip, with optional verbosity:

**Compact form** (for authoring, simple content):
```yaml
content:
  - heading: "Chapter 1"
    level: 1
  - paragraph: "Normal paragraph *with italic*"
  - paragraph: "Another paragraph with **bold** text"
```

**Explicit form** (for complex formatting, round-trip preservation):
```yaml
content:
  - paragraph:
      style: Heading1
      runs:
        - text: "Chapter 1"
          bold: true
          font: Calibri
          size: 16pt
  - paragraph:
      runs:
        - text: "Normal paragraph "
        - text: "with italic"
          italic: true
```

**Both forms compile to the same DOCX**. Decomposition produces the explicit form, which can optionally be "simplified" to compact form for readability.

**Compilation flow**:
```
Compact YAML ──normalize──▶ Explicit YAML ──compile──▶ DOCX
                                  ▲
                                  │
                             decompose
                                  │
                               DOCX
```

---

## Example: Full Document Definition

```yaml
# report.docx.yaml
document:
  title: "Q4 Sales Report"
  author: "{{ env.USER }}"

styles:
  inherit: corporate-theme.yaml  # Reusable style definitions

sections:
  - name: cover
    content:
      - heading: "{{ title }}"
        level: 1
      - paragraph: "Generated: {{ now().strftime('%Y-%m-%d') }}"
        style: subtitle

  - name: executive-summary
    header: "{{ title }} | Page {{ page_number }}"
    content:
      - heading: "Executive Summary"
        level: 1
      - paragraph: |
          Total revenue for Q4 was **{{ query('total_revenue') | currency }}**,
          representing a {{ query('yoy_growth') }}% increase year-over-year.

      - table:
          source: "{{ query('revenue_by_region') }}"
          columns:
            - field: region
              header: "Region"
            - field: revenue
              header: "Revenue"
              format: currency
            - field: growth
              header: "YoY Growth"
              format: percent
          style: striped-table

  - name: detailed-analysis
    content:
      - for: region in query('regions')
        content:
          - heading: "{{ region.name }}"
            level: 2
          - paragraph: "{{ region.summary }}"
```

---

## Project Structure (dbt-inspired)

```
my_reports/
├── reports/
│   ├── quarterly_sales.docx.yaml
│   └── monthly_dashboard.docx.yaml
├── queries/
│   ├── total_revenue.sql
│   └── revenue_by_region.sql
├── styles/
│   └── corporate.yaml
├── profiles.yaml          # DB connections
└── docx_project.yaml      # Project config
```

---

## Implementation Roadmap

### Phase 1: Foundation & Round-Trip Core

**Goal**: Prove visual-fidelity DOCX ↔ YAML round-trip works

1. **Build DOCX decomposer**
   - Unzip DOCX, parse document.xml and styles.xml
   - Extract paragraphs, runs, and formatting
   - Convert to explicit YAML representation
   - Handle images (extract to separate files, reference in YAML)

2. **Build DOCX compiler**
   - YAML → WordprocessingML XML
   - Generate required supporting files (styles, relationships, content types)
   - Package into valid DOCX ZIP

3. **Test round-trip fidelity**
   - Take sample DOCX files → decompose → recompile
   - Visual comparison: original vs recompiled should look identical
   - Test with: plain text, formatted text, headings, simple tables

**Deliverable**: Python script (~200-400 lines) using `zipfile`, `lxml`, and `pyyaml` that can round-trip a simple DOCX file.

### Phase 2: High-Level Authoring Format

**Goal**: Create ergonomic YAML schema for writing documents from scratch

1. **Define high-level schema**
   - Sections, paragraphs, headings, tables, lists
   - Markdown-style inline formatting (`**bold**`, `*italic*`)
   - Style references and definitions

2. **Build high-level compiler**
   - Parse high-level YAML
   - Generate explicit YAML (or directly to DOCX)
   - Handle Markdown → runs conversion

3. **Section support**
   - Headers/footers per section
   - Page setup (margins, orientation, size)
   - Page numbering

**Deliverable**: Ability to write a multi-section document with headers/footers entirely in YAML.

### Phase 3: Query & Data Integration

**Goal**: Enable data-driven documents

1. **Query interface**
   - SQL file execution (with Jinja templating)
   - Inline SQL support
   - Python function registration

2. **Data binding**
   - Scalar values: `{{ query('metric') }}`
   - Tables: auto-generate from query results
   - Loops: `for row in query('data')`

3. **Connection management**
   - profiles.yaml for DB connections (like dbt)
   - Environment variable support
   - Connection pooling

**Deliverable**: Generate a report with live data from a database, including formatted tables.

### Phase 4: Advanced Features

**Goal**: Handle complex real-world documents

1. **Images and media**
   - Embed from file paths
   - Embed from URLs
   - Sizing and positioning

2. **Charts**
   - Integration with matplotlib or similar
   - Render chart → embed as image
   - (Stretch: native OOXML charts)

3. **Table of contents**
   - Auto-generate from headings
   - Page number references

4. **Cross-references and bookmarks**
   - Internal document links
   - Figure/table numbering

5. **Conditional content**
   - `{% if %}` blocks in Jinja
   - Show/hide sections based on data

**Deliverable**: Full-featured report generation matching typical business document needs.

### Phase 5: CLI & Developer Experience

**Goal**: Make it pleasant to use

1. **CLI commands**
   ```bash
   docx compile report.yaml -o report.docx
   docx decompose input.docx -o output.yaml
   docx validate report.yaml
   docx watch reports/ --output dist/
   ```

2. **Watch mode** - Recompile on file changes during development

3. **Error messages** - Clear errors with YAML line numbers

4. **VS Code extension**
   - Syntax highlighting for `.docx.yaml` files
   - Schema validation
   - Preview pane (stretch goal)

**Deliverable**: Published Python package with CLI, installable via pip.

---

## Technical Stack

- **Language**: Python (best ecosystem for data/BI, pandas, sqlalchemy, dbt compatibility)
- **DOCX generation**: Build on `python-docx` or direct XML generation with `lxml`
- **Templating**: Jinja2 (same as dbt)
- **YAML parsing**: PyYAML or ruamel.yaml (preserves comments)
- **CLI**: Click or Typer
- **Database connectivity**: SQLAlchemy

---

## Existing Tools & How This Differs

| Tool | Approach | Gap This Project Fills |
|------|----------|------------------------|
| **python-docx** | Programmatic Python API | No declarative format, no data binding |
| **docxtpl** | Jinja2 templates in DOCX | Must start from DOCX template, can't define structure in code |
| **Pandoc** | Markdown → DOCX | Limited control, no data binding, no round-trip |
| **Apache POI** | Java programmatic | Wrong ecosystem for BI/data teams |
| **Open XML SDK** | .NET low-level | Extremely verbose, requires OOXML expertise |

**This project's differentiation**:
1. YAML-first declarative document definition
2. First-class query/data integration (like dbt for documents)
3. Round-trip capability (edit existing DOCX in YAML)
4. Designed for BI/data professionals, not just developers

---

## Success Criteria

1. **Round-trip works**: A typical business document (text, tables, headers, images) survives decompose → edit → recompile without visual changes
2. **Authoring is pleasant**: Writing a report in YAML is faster than fighting with Word for programmatic content
3. **Data integration is seamless**: Query results flow into documents as naturally as they flow into dbt models
4. **Reproducible**: Same YAML + same data = identical DOCX output

---

## Open Questions for Future Consideration

1. **Chart support depth**: Native OOXML charts vs. matplotlib images?
2. **Style theme distribution**: How to share corporate styles across projects?
3. **Incremental compilation**: Only rebuild changed documents?
4. **Cloud deployment**: Run as a service for scheduled report generation?
5. **Other formats**: When to tackle PPTX and XLSX?

---

## References

- [OOXML Specification](http://officeopenxml.com/)
- [python-docx documentation](https://python-docx.readthedocs.io/)
- [dbt documentation](https://docs.getdbt.com/) (inspiration for project structure)
- [Jinja2 documentation](https://jinja.palletsprojects.com/)
