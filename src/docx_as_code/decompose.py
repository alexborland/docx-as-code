"""
DOCX Decomposer: Convert DOCX files to YAML representation.

This module extracts the visual content from DOCX files and converts it
to a structured YAML format that can be edited and recompiled.
"""

import zipfile
import yaml
from pathlib import Path
from typing import Any
from lxml import etree

# OOXML namespaces
NAMESPACES = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    'dc': 'http://purl.org/dc/elements/1.1/',
    'dcterms': 'http://purl.org/dc/terms/',
}


def nsmap(prefix: str, tag: str) -> str:
    """Create a namespaced tag name."""
    return f"{{{NAMESPACES[prefix]}}}{tag}"


class DocxDecomposer:
    """Decompose a DOCX file into a YAML-serializable structure."""

    def __init__(self, docx_path: str | Path):
        self.docx_path = Path(docx_path)
        self.zip_file = None
        self.document_xml = None
        self.styles_xml = None
        self.numbering_xml = None
        self.relationships = {}
        self.styles = {}
        self.media_files = {}

    def decompose(self) -> dict[str, Any]:
        """Decompose the DOCX file and return a dictionary structure."""
        with zipfile.ZipFile(self.docx_path, 'r') as zf:
            self.zip_file = zf

            # Parse core components
            self._parse_relationships()
            self._parse_styles()
            self._parse_numbering()
            self._extract_media()

            # Parse main document
            doc_xml = zf.read('word/document.xml')
            self.document_xml = etree.fromstring(doc_xml)

            # Build the output structure
            result = {
                'docx_as_code_version': '0.1.0',
                'metadata': self._extract_metadata(),
                'styles': self._extract_style_definitions(),
                'sections': self._extract_sections(),
            }

            # Add media references if any
            if self.media_files:
                result['media'] = self.media_files

            return result

    def _parse_relationships(self):
        """Parse document relationships."""
        try:
            rels_xml = self.zip_file.read('word/_rels/document.xml.rels')
            rels_tree = etree.fromstring(rels_xml)

            for rel in rels_tree.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                rel_id = rel.get('Id')
                rel_type = rel.get('Type', '').split('/')[-1]
                rel_target = rel.get('Target')
                self.relationships[rel_id] = {
                    'type': rel_type,
                    'target': rel_target
                }
        except KeyError:
            pass  # No relationships file

    def _parse_styles(self):
        """Parse styles.xml to build style definitions."""
        try:
            styles_xml = self.zip_file.read('word/styles.xml')
            self.styles_xml = etree.fromstring(styles_xml)

            for style in self.styles_xml.findall('.//w:style', NAMESPACES):
                style_id = style.get(nsmap('w', 'styleId'))
                if style_id:
                    self.styles[style_id] = self._parse_style_element(style)
        except KeyError:
            pass  # No styles file

    def _parse_style_element(self, style_elem) -> dict:
        """Parse a single style element."""
        result = {
            'type': style_elem.get(nsmap('w', 'type')),
        }

        # Get style name
        name_elem = style_elem.find('w:name', NAMESPACES)
        if name_elem is not None:
            result['name'] = name_elem.get(nsmap('w', 'val'))

        # Get basedOn
        based_on = style_elem.find('w:basedOn', NAMESPACES)
        if based_on is not None:
            result['basedOn'] = based_on.get(nsmap('w', 'val'))

        # Get paragraph properties
        pPr = style_elem.find('w:pPr', NAMESPACES)
        if pPr is not None:
            result['paragraphProperties'] = self._parse_paragraph_properties(pPr)

        # Get run properties
        rPr = style_elem.find('w:rPr', NAMESPACES)
        if rPr is not None:
            result['runProperties'] = self._parse_run_properties(rPr)

        return result

    def _parse_numbering(self):
        """Parse numbering.xml for list definitions."""
        try:
            numbering_xml = self.zip_file.read('word/numbering.xml')
            self.numbering_xml = etree.fromstring(numbering_xml)
        except KeyError:
            pass  # No numbering file

    def _extract_media(self):
        """Extract media file references."""
        for name in self.zip_file.namelist():
            if name.startswith('word/media/'):
                filename = name.split('/')[-1]
                self.media_files[filename] = {
                    'path': name,
                    'size': self.zip_file.getinfo(name).file_size
                }

    def _extract_metadata(self) -> dict:
        """Extract document metadata from docProps/core.xml."""
        metadata = {}
        try:
            core_xml = self.zip_file.read('docProps/core.xml')
            core_tree = etree.fromstring(core_xml)

            # Title
            title = core_tree.find('.//dc:title', NAMESPACES)
            if title is not None and title.text:
                metadata['title'] = title.text

            # Creator/Author
            creator = core_tree.find('.//dc:creator', NAMESPACES)
            if creator is not None and creator.text:
                metadata['author'] = creator.text

            # Created date
            created = core_tree.find('.//dcterms:created', NAMESPACES)
            if created is not None and created.text:
                metadata['created'] = created.text

            # Modified date
            modified = core_tree.find('.//dcterms:modified', NAMESPACES)
            if modified is not None and modified.text:
                metadata['modified'] = modified.text

        except KeyError:
            pass  # No core.xml

        return metadata if metadata else None

    def _extract_style_definitions(self) -> dict | None:
        """Extract relevant style definitions."""
        if not self.styles:
            return None

        # Only include styles that are actually used or have visual properties
        relevant_styles = {}
        for style_id, style_def in self.styles.items():
            if style_def.get('paragraphProperties') or style_def.get('runProperties'):
                relevant_styles[style_id] = style_def

        return relevant_styles if relevant_styles else None

    def _extract_sections(self) -> list[dict]:
        """Extract document sections."""
        sections = []

        body = self.document_xml.find('.//w:body', NAMESPACES)
        if body is None:
            return sections

        # For now, treat the entire document as a single section
        # TODO: Handle multiple sections with different properties
        section = {
            'content': []
        }

        # Extract header/footer if present
        header_footer = self._extract_header_footer()
        if header_footer.get('header'):
            section['header'] = header_footer['header']
        if header_footer.get('footer'):
            section['footer'] = header_footer['footer']

        # Extract content elements
        for child in body:
            tag = etree.QName(child).localname

            if tag == 'p':
                para = self._parse_paragraph(child)
                if para:
                    section['content'].append(para)
            elif tag == 'tbl':
                table = self._parse_table(child)
                if table:
                    section['content'].append(table)
            elif tag == 'sectPr':
                # Section properties - extract page setup
                section['pageSetup'] = self._parse_section_properties(child)

        sections.append(section)
        return sections

    def _extract_header_footer(self) -> dict:
        """Extract header and footer content."""
        result = {}

        # Find section properties to get header/footer references
        sectPr = self.document_xml.find('.//w:sectPr', NAMESPACES)
        if sectPr is None:
            return result

        # Header reference
        headerRef = sectPr.find('w:headerReference', NAMESPACES)
        if headerRef is not None:
            rel_id = headerRef.get(nsmap('r', 'id'))
            if rel_id and rel_id in self.relationships:
                header_target = self.relationships[rel_id]['target']
                result['header'] = self._parse_header_footer_file(f'word/{header_target}')

        # Footer reference
        footerRef = sectPr.find('w:footerReference', NAMESPACES)
        if footerRef is not None:
            rel_id = footerRef.get(nsmap('r', 'id'))
            if rel_id and rel_id in self.relationships:
                footer_target = self.relationships[rel_id]['target']
                result['footer'] = self._parse_header_footer_file(f'word/{footer_target}')

        return result

    def _parse_header_footer_file(self, path: str) -> dict | None:
        """Parse a header or footer XML file."""
        try:
            xml_content = self.zip_file.read(path)
            tree = etree.fromstring(xml_content)

            content = []
            for p in tree.findall('.//w:p', NAMESPACES):
                para = self._parse_paragraph(p)
                if para:
                    content.append(para)

            if content:
                return {'content': content}
        except KeyError:
            pass

        return None

    def _parse_paragraph(self, p_elem) -> dict | None:
        """Parse a paragraph element."""
        result = {'type': 'paragraph'}

        # Get paragraph properties
        pPr = p_elem.find('w:pPr', NAMESPACES)
        if pPr is not None:
            props = self._parse_paragraph_properties(pPr)
            if props:
                result.update(props)

        # Get runs (text content)
        runs = []
        for child in p_elem:
            tag = etree.QName(child).localname

            if tag == 'r':
                run = self._parse_run(child)
                if run:
                    runs.append(run)
            elif tag == 'hyperlink':
                # Handle hyperlinks
                for r in child.findall('w:r', NAMESPACES):
                    run = self._parse_run(r)
                    if run:
                        # Get hyperlink target
                        rel_id = child.get(nsmap('r', 'id'))
                        if rel_id and rel_id in self.relationships:
                            run['hyperlink'] = self.relationships[rel_id]['target']
                        runs.append(run)

        if runs:
            # Simplify if there's only one run with just text
            if len(runs) == 1 and list(runs[0].keys()) == ['text']:
                result['text'] = runs[0]['text']
            else:
                result['runs'] = runs
        else:
            # Empty paragraph
            result['text'] = ''

        return result

    def _parse_paragraph_properties(self, pPr) -> dict:
        """Parse paragraph properties."""
        props = {}

        # Style reference
        pStyle = pPr.find('w:pStyle', NAMESPACES)
        if pStyle is not None:
            props['style'] = pStyle.get(nsmap('w', 'val'))

        # Alignment
        jc = pPr.find('w:jc', NAMESPACES)
        if jc is not None:
            props['alignment'] = jc.get(nsmap('w', 'val'))

        # Spacing
        spacing = pPr.find('w:spacing', NAMESPACES)
        if spacing is not None:
            spacing_props = {}
            for attr in ['before', 'after', 'line', 'lineRule']:
                val = spacing.get(nsmap('w', attr))
                if val:
                    spacing_props[attr] = val
            if spacing_props:
                props['spacing'] = spacing_props

        # Indentation
        ind = pPr.find('w:ind', NAMESPACES)
        if ind is not None:
            ind_props = {}
            for attr in ['left', 'right', 'firstLine', 'hanging']:
                val = ind.get(nsmap('w', attr))
                if val:
                    ind_props[attr] = val
            if ind_props:
                props['indentation'] = ind_props

        # Numbering (lists)
        numPr = pPr.find('w:numPr', NAMESPACES)
        if numPr is not None:
            num_props = {}
            ilvl = numPr.find('w:ilvl', NAMESPACES)
            if ilvl is not None:
                num_props['level'] = int(ilvl.get(nsmap('w', 'val'), 0))
            numId = numPr.find('w:numId', NAMESPACES)
            if numId is not None:
                num_props['numId'] = int(numId.get(nsmap('w', 'val'), 0))
            if num_props:
                props['numbering'] = num_props

        return props

    def _parse_run(self, r_elem) -> dict | None:
        """Parse a run element."""
        result = {}

        # Get run properties
        rPr = r_elem.find('w:rPr', NAMESPACES)
        if rPr is not None:
            props = self._parse_run_properties(rPr)
            result.update(props)

        # Get text content
        text_parts = []
        for child in r_elem:
            tag = etree.QName(child).localname

            if tag == 't':
                text_parts.append(child.text or '')
            elif tag == 'tab':
                text_parts.append('\t')
            elif tag == 'br':
                br_type = child.get(nsmap('w', 'type'))
                if br_type == 'page':
                    text_parts.append('\f')  # Form feed for page break
                else:
                    text_parts.append('\n')
            elif tag == 'drawing':
                # Handle images
                image_info = self._parse_drawing(child)
                if image_info:
                    result['image'] = image_info

        if text_parts:
            result['text'] = ''.join(text_parts)

        return result if result else None

    def _parse_run_properties(self, rPr) -> dict:
        """Parse run properties (character formatting)."""
        props = {}

        # Bold
        b = rPr.find('w:b', NAMESPACES)
        if b is not None:
            val = b.get(nsmap('w', 'val'))
            props['bold'] = val != '0' and val != 'false'

        # Italic
        i = rPr.find('w:i', NAMESPACES)
        if i is not None:
            val = i.get(nsmap('w', 'val'))
            props['italic'] = val != '0' and val != 'false'

        # Underline
        u = rPr.find('w:u', NAMESPACES)
        if u is not None:
            val = u.get(nsmap('w', 'val'))
            if val and val != 'none':
                props['underline'] = val

        # Strike through
        strike = rPr.find('w:strike', NAMESPACES)
        if strike is not None:
            val = strike.get(nsmap('w', 'val'))
            props['strike'] = val != '0' and val != 'false'

        # Font
        rFonts = rPr.find('w:rFonts', NAMESPACES)
        if rFonts is not None:
            font = rFonts.get(nsmap('w', 'ascii')) or rFonts.get(nsmap('w', 'hAnsi'))
            if font:
                props['font'] = font

        # Font size (in half-points)
        sz = rPr.find('w:sz', NAMESPACES)
        if sz is not None:
            val = sz.get(nsmap('w', 'val'))
            if val:
                # Convert half-points to points
                props['size'] = f"{int(val) / 2}pt"

        # Color
        color = rPr.find('w:color', NAMESPACES)
        if color is not None:
            val = color.get(nsmap('w', 'val'))
            if val and val != 'auto':
                props['color'] = f"#{val}"

        # Highlight
        highlight = rPr.find('w:highlight', NAMESPACES)
        if highlight is not None:
            val = highlight.get(nsmap('w', 'val'))
            if val:
                props['highlight'] = val

        # Character style reference
        rStyle = rPr.find('w:rStyle', NAMESPACES)
        if rStyle is not None:
            props['characterStyle'] = rStyle.get(nsmap('w', 'val'))

        return props

    def _parse_drawing(self, drawing_elem) -> dict | None:
        """Parse a drawing element (images)."""
        # Look for blip (the actual image reference)
        blip = drawing_elem.find('.//a:blip', NAMESPACES)
        if blip is not None:
            rel_id = blip.get(nsmap('r', 'embed'))
            if rel_id and rel_id in self.relationships:
                target = self.relationships[rel_id]['target']
                filename = target.split('/')[-1]
                return {'file': filename}

        return None

    def _parse_table(self, tbl_elem) -> dict:
        """Parse a table element."""
        result = {
            'type': 'table',
            'rows': []
        }

        # Table properties
        tblPr = tbl_elem.find('w:tblPr', NAMESPACES)
        if tblPr is not None:
            props = self._parse_table_properties(tblPr)
            if props:
                result['properties'] = props

        # Table grid (column definitions)
        tblGrid = tbl_elem.find('w:tblGrid', NAMESPACES)
        if tblGrid is not None:
            cols = []
            for gridCol in tblGrid.findall('w:gridCol', NAMESPACES):
                width = gridCol.get(nsmap('w', 'w'))
                if width:
                    cols.append({'width': width})
            if cols:
                result['columns'] = cols

        # Table rows
        for tr in tbl_elem.findall('w:tr', NAMESPACES):
            row = self._parse_table_row(tr)
            if row:
                result['rows'].append(row)

        return result

    def _parse_table_properties(self, tblPr) -> dict:
        """Parse table properties."""
        props = {}

        # Table style
        tblStyle = tblPr.find('w:tblStyle', NAMESPACES)
        if tblStyle is not None:
            props['style'] = tblStyle.get(nsmap('w', 'val'))

        # Table width
        tblW = tblPr.find('w:tblW', NAMESPACES)
        if tblW is not None:
            props['width'] = {
                'value': tblW.get(nsmap('w', 'w')),
                'type': tblW.get(nsmap('w', 'type'))
            }

        # Table borders
        tblBorders = tblPr.find('w:tblBorders', NAMESPACES)
        if tblBorders is not None:
            borders = {}
            for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                border = tblBorders.find(f'w:{border_name}', NAMESPACES)
                if border is not None:
                    borders[border_name] = {
                        'style': border.get(nsmap('w', 'val')),
                        'size': border.get(nsmap('w', 'sz')),
                        'color': border.get(nsmap('w', 'color'))
                    }
            if borders:
                props['borders'] = borders

        return props

    def _parse_table_row(self, tr_elem) -> dict:
        """Parse a table row."""
        row = {'cells': []}

        # Row properties
        trPr = tr_elem.find('w:trPr', NAMESPACES)
        if trPr is not None:
            # Row height
            trHeight = trPr.find('w:trHeight', NAMESPACES)
            if trHeight is not None:
                row['height'] = trHeight.get(nsmap('w', 'val'))

        # Cells
        for tc in tr_elem.findall('w:tc', NAMESPACES):
            cell = self._parse_table_cell(tc)
            row['cells'].append(cell)

        return row

    def _parse_table_cell(self, tc_elem) -> dict:
        """Parse a table cell."""
        cell = {}

        # Cell properties
        tcPr = tc_elem.find('w:tcPr', NAMESPACES)
        if tcPr is not None:
            # Cell width
            tcW = tcPr.find('w:tcW', NAMESPACES)
            if tcW is not None:
                cell['width'] = tcW.get(nsmap('w', 'w'))

            # Cell shading (background color)
            shd = tcPr.find('w:shd', NAMESPACES)
            if shd is not None:
                fill = shd.get(nsmap('w', 'fill'))
                if fill and fill != 'auto':
                    cell['fill'] = f"#{fill}"

            # Vertical merge
            vMerge = tcPr.find('w:vMerge', NAMESPACES)
            if vMerge is not None:
                val = vMerge.get(nsmap('w', 'val'))
                cell['vMerge'] = val if val else 'continue'

            # Grid span (horizontal merge)
            gridSpan = tcPr.find('w:gridSpan', NAMESPACES)
            if gridSpan is not None:
                cell['gridSpan'] = int(gridSpan.get(nsmap('w', 'val'), 1))

        # Cell content (paragraphs)
        content = []
        for p in tc_elem.findall('w:p', NAMESPACES):
            para = self._parse_paragraph(p)
            if para:
                content.append(para)

        # Simplify single paragraph cells
        if len(content) == 1:
            para = content[0]
            if 'text' in para and len(para) <= 2:  # Just type and text
                cell['text'] = para['text']
            else:
                cell['content'] = content
        elif content:
            cell['content'] = content
        else:
            cell['text'] = ''

        return cell

    def _parse_section_properties(self, sectPr) -> dict:
        """Parse section properties (page setup)."""
        props = {}

        # Page size
        pgSz = sectPr.find('w:pgSz', NAMESPACES)
        if pgSz is not None:
            props['pageSize'] = {
                'width': pgSz.get(nsmap('w', 'w')),
                'height': pgSz.get(nsmap('w', 'h')),
            }
            orient = pgSz.get(nsmap('w', 'orient'))
            if orient:
                props['pageSize']['orientation'] = orient

        # Page margins
        pgMar = sectPr.find('w:pgMar', NAMESPACES)
        if pgMar is not None:
            margins = {}
            for attr in ['top', 'right', 'bottom', 'left', 'header', 'footer', 'gutter']:
                val = pgMar.get(nsmap('w', attr))
                if val:
                    margins[attr] = val
            if margins:
                props['margins'] = margins

        # Columns
        cols = sectPr.find('w:cols', NAMESPACES)
        if cols is not None:
            num = cols.get(nsmap('w', 'num'))
            if num and int(num) > 1:
                props['columns'] = int(num)

        return props


def decompose_docx(docx_path: str | Path, output_path: str | Path = None) -> dict:
    """
    Decompose a DOCX file into a YAML-serializable dictionary.

    Args:
        docx_path: Path to the input DOCX file
        output_path: Optional path to write YAML output

    Returns:
        Dictionary representation of the document
    """
    decomposer = DocxDecomposer(docx_path)
    result = decomposer.decompose()

    if output_path:
        output_path = Path(output_path)
        with open(output_path, 'w', encoding='utf-8') as f:
            yaml.dump(result, f, default_flow_style=False, allow_unicode=True, sort_keys=False)

    return result


# Custom YAML representer to handle None values cleanly
def represent_none(dumper, _):
    return dumper.represent_scalar('tag:yaml.org,2002:null', '')


yaml.add_representer(type(None), represent_none)


if __name__ == '__main__':
    import sys

    if len(sys.argv) < 2:
        print("Usage: python decompose.py <input.docx> [output.yaml]")
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None

    result = decompose_docx(input_file, output_file)

    if not output_file:
        print(yaml.dump(result, default_flow_style=False, allow_unicode=True, sort_keys=False))
