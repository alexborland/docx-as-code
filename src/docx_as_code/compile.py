"""
DOCX Compiler: Convert YAML representation back to DOCX files.

This module takes a YAML structure (as produced by the decomposer) and
compiles it into a valid DOCX file.
"""

import zipfile
import yaml
from pathlib import Path
from typing import Any
from lxml import etree
from io import BytesIO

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
    'xsi': 'http://www.w3.org/2001/XMLSchema-instance',
}

# Namespace prefixes for element creation
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'
CT = '{http://schemas.openxmlformats.org/package/2006/content-types}'
CP = '{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}'
DC = '{http://purl.org/dc/elements/1.1/}'
DCTERMS = '{http://purl.org/dc/terms/}'
XSI = '{http://www.w3.org/2001/XMLSchema-instance}'


class DocxCompiler:
    """Compile a YAML structure into a DOCX file."""

    def __init__(self, data: dict):
        self.data = data
        self.relationships = []
        self.rel_id_counter = 1
        self.header_xml = None
        self.footer_xml = None
        self.header_rel_id = None
        self.footer_rel_id = None

    def compile(self, output_path: str | Path):
        """Compile the data to a DOCX file."""
        output_path = Path(output_path)

        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            # Build document content first (to collect relationships)
            document_xml = self._build_document()

            # Build supporting files
            content_types = self._build_content_types()
            root_rels = self._build_root_relationships()
            doc_rels = self._build_document_relationships()
            styles_xml = self._build_styles()
            core_props = self._build_core_properties()
            settings_xml = self._build_settings()

            # Write all files to the ZIP
            zf.writestr('[Content_Types].xml', self._serialize_xml(content_types))
            zf.writestr('_rels/.rels', self._serialize_xml(root_rels))
            zf.writestr('word/document.xml', self._serialize_xml(document_xml))
            zf.writestr('word/_rels/document.xml.rels', self._serialize_xml(doc_rels))
            zf.writestr('word/styles.xml', self._serialize_xml(styles_xml))
            zf.writestr('docProps/core.xml', self._serialize_xml(core_props))
            zf.writestr('word/settings.xml', self._serialize_xml(settings_xml))

            # Write header if present
            if self.header_xml is not None:
                zf.writestr('word/header1.xml', self._serialize_xml(self.header_xml))

            # Write footer if present
            if self.footer_xml is not None:
                zf.writestr('word/footer1.xml', self._serialize_xml(self.footer_xml))

    def _serialize_xml(self, element) -> bytes:
        """Serialize an XML element to bytes with proper declaration."""
        return etree.tostring(
            element,
            xml_declaration=True,
            encoding='UTF-8',
            standalone=True
        )

    def _get_next_rel_id(self) -> str:
        """Get the next relationship ID."""
        rel_id = f'rId{self.rel_id_counter}'
        self.rel_id_counter += 1
        return rel_id

    def _build_content_types(self) -> etree._Element:
        """Build [Content_Types].xml."""
        types = etree.Element(f'{CT}Types')

        # Default types
        etree.SubElement(types, f'{CT}Default', Extension='rels',
                         ContentType='application/vnd.openxmlformats-package.relationships+xml')
        etree.SubElement(types, f'{CT}Default', Extension='xml',
                         ContentType='application/xml')

        # Override types
        etree.SubElement(types, f'{CT}Override', PartName='/word/document.xml',
                         ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
        etree.SubElement(types, f'{CT}Override', PartName='/word/styles.xml',
                         ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml')
        etree.SubElement(types, f'{CT}Override', PartName='/word/settings.xml',
                         ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml')
        etree.SubElement(types, f'{CT}Override', PartName='/docProps/core.xml',
                         ContentType='application/vnd.openxmlformats-package.core-properties+xml')

        # Header/footer if present
        if self.header_xml is not None:
            etree.SubElement(types, f'{CT}Override', PartName='/word/header1.xml',
                             ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')
        if self.footer_xml is not None:
            etree.SubElement(types, f'{CT}Override', PartName='/word/footer1.xml',
                             ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml')

        return types

    def _build_root_relationships(self) -> etree._Element:
        """Build _rels/.rels."""
        rels = etree.Element(f'{REL}Relationships')

        etree.SubElement(rels, f'{REL}Relationship',
                         Id='rId1',
                         Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
                         Target='word/document.xml')
        etree.SubElement(rels, f'{REL}Relationship',
                         Id='rId2',
                         Type='http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
                         Target='docProps/core.xml')

        return rels

    def _build_document_relationships(self) -> etree._Element:
        """Build word/_rels/document.xml.rels."""
        rels = etree.Element(f'{REL}Relationships')

        # Styles relationship
        etree.SubElement(rels, f'{REL}Relationship',
                         Id=self._get_next_rel_id(),
                         Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
                         Target='styles.xml')

        # Settings relationship
        etree.SubElement(rels, f'{REL}Relationship',
                         Id=self._get_next_rel_id(),
                         Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
                         Target='settings.xml')

        # Header relationship if present
        if self.header_xml is not None:
            self.header_rel_id = self._get_next_rel_id()
            etree.SubElement(rels, f'{REL}Relationship',
                             Id=self.header_rel_id,
                             Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
                             Target='header1.xml')

        # Footer relationship if present
        if self.footer_xml is not None:
            self.footer_rel_id = self._get_next_rel_id()
            etree.SubElement(rels, f'{REL}Relationship',
                             Id=self.footer_rel_id,
                             Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
                             Target='footer1.xml')

        return rels

    def _build_document(self) -> etree._Element:
        """Build word/document.xml."""
        # Create document element with namespaces
        nsmap = {
            'w': NAMESPACES['w'],
            'r': NAMESPACES['r'],
        }
        document = etree.Element(f'{W}document', nsmap=nsmap)
        body = etree.SubElement(document, f'{W}body')

        # Process sections
        sections = self.data.get('sections', [])
        for section in sections:
            # Build header/footer first if present
            if 'header' in section:
                self.header_xml = self._build_header_footer('header', section['header'])
            if 'footer' in section:
                self.footer_xml = self._build_header_footer('footer', section['footer'])

            # Process content
            content = section.get('content', [])
            for item in content:
                item_type = item.get('type')
                if item_type == 'paragraph':
                    para_elem = self._build_paragraph(item)
                    body.append(para_elem)
                elif item_type == 'table':
                    table_elem = self._build_table(item)
                    body.append(table_elem)

            # Add section properties at the end
            sectPr = self._build_section_properties(section)
            body.append(sectPr)

        return document

    def _build_header_footer(self, hf_type: str, data: dict) -> etree._Element:
        """Build a header or footer XML file."""
        nsmap = {
            'w': NAMESPACES['w'],
            'r': NAMESPACES['r'],
        }

        if hf_type == 'header':
            root = etree.Element(f'{W}hdr', nsmap=nsmap)
        else:
            root = etree.Element(f'{W}ftr', nsmap=nsmap)

        content = data.get('content', [])
        for item in content:
            if item.get('type') == 'paragraph':
                para_elem = self._build_paragraph(item)
                root.append(para_elem)

        return root

    def _build_section_properties(self, section: dict) -> etree._Element:
        """Build section properties element."""
        sectPr = etree.Element(f'{W}sectPr')

        # Header reference
        if self.header_rel_id:
            etree.SubElement(sectPr, f'{W}headerReference',
                             {f'{W}type': 'default', f'{R}id': self.header_rel_id})

        # Footer reference
        if self.footer_rel_id:
            etree.SubElement(sectPr, f'{W}footerReference',
                             {f'{W}type': 'default', f'{R}id': self.footer_rel_id})

        # Page setup
        page_setup = section.get('pageSetup', {})

        # Page size
        page_size = page_setup.get('pageSize', {})
        pgSz = etree.SubElement(sectPr, f'{W}pgSz')
        pgSz.set(f'{W}w', page_size.get('width', '12240'))
        pgSz.set(f'{W}h', page_size.get('height', '15840'))
        if 'orientation' in page_size:
            pgSz.set(f'{W}orient', page_size['orientation'])

        # Page margins
        margins = page_setup.get('margins', {})
        pgMar = etree.SubElement(sectPr, f'{W}pgMar')
        pgMar.set(f'{W}top', margins.get('top', '1440'))
        pgMar.set(f'{W}right', margins.get('right', '1440'))
        pgMar.set(f'{W}bottom', margins.get('bottom', '1440'))
        pgMar.set(f'{W}left', margins.get('left', '1440'))
        pgMar.set(f'{W}header', margins.get('header', '720'))
        pgMar.set(f'{W}footer', margins.get('footer', '720'))
        pgMar.set(f'{W}gutter', margins.get('gutter', '0'))

        return sectPr

    def _build_paragraph(self, para: dict) -> etree._Element:
        """Build a paragraph element."""
        p = etree.Element(f'{W}p')

        # Paragraph properties
        pPr = self._build_paragraph_properties(para)
        if len(pPr) > 0 or pPr.attrib:
            p.append(pPr)

        # Handle simple text case
        if 'text' in para:
            run = self._build_run({'text': para['text']})
            p.append(run)
        # Handle runs case
        elif 'runs' in para:
            for run_data in para['runs']:
                run = self._build_run(run_data)
                p.append(run)

        return p

    def _build_paragraph_properties(self, para: dict) -> etree._Element:
        """Build paragraph properties element."""
        pPr = etree.Element(f'{W}pPr')

        # Style
        if 'style' in para:
            etree.SubElement(pPr, f'{W}pStyle', {f'{W}val': para['style']})

        # Alignment
        if 'alignment' in para:
            etree.SubElement(pPr, f'{W}jc', {f'{W}val': para['alignment']})

        # Spacing
        if 'spacing' in para:
            spacing = para['spacing']
            spacing_elem = etree.SubElement(pPr, f'{W}spacing')
            for attr in ['before', 'after', 'line', 'lineRule']:
                if attr in spacing:
                    spacing_elem.set(f'{W}{attr}', str(spacing[attr]))

        # Indentation
        if 'indentation' in para:
            ind = para['indentation']
            ind_elem = etree.SubElement(pPr, f'{W}ind')
            for attr in ['left', 'right', 'firstLine', 'hanging']:
                if attr in ind:
                    ind_elem.set(f'{W}{attr}', str(ind[attr]))

        # Numbering (lists)
        if 'numbering' in para:
            numPr = etree.SubElement(pPr, f'{W}numPr')
            if 'level' in para['numbering']:
                etree.SubElement(numPr, f'{W}ilvl', {f'{W}val': str(para['numbering']['level'])})
            if 'numId' in para['numbering']:
                etree.SubElement(numPr, f'{W}numId', {f'{W}val': str(para['numbering']['numId'])})

        return pPr

    def _build_run(self, run_data: dict) -> etree._Element:
        """Build a run element."""
        r = etree.Element(f'{W}r')

        # Run properties
        rPr = self._build_run_properties(run_data)
        if len(rPr) > 0:
            r.append(rPr)

        # Text content
        if 'text' in run_data:
            text = run_data['text']
            # Handle special characters
            for part in self._split_text_with_special(text):
                if part == '\t':
                    etree.SubElement(r, f'{W}tab')
                elif part == '\n':
                    etree.SubElement(r, f'{W}br')
                elif part == '\f':
                    etree.SubElement(r, f'{W}br', {f'{W}type': 'page'})
                else:
                    t = etree.SubElement(r, f'{W}t')
                    t.text = part
                    # Preserve spaces
                    if part.startswith(' ') or part.endswith(' '):
                        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

        return r

    def _split_text_with_special(self, text: str) -> list[str]:
        """Split text into parts, separating special characters."""
        if not text:
            return []

        parts = []
        current = []

        for char in text:
            if char in '\t\n\f':
                if current:
                    parts.append(''.join(current))
                    current = []
                parts.append(char)
            else:
                current.append(char)

        if current:
            parts.append(''.join(current))

        return parts

    def _build_run_properties(self, run_data: dict) -> etree._Element:
        """Build run properties element."""
        rPr = etree.Element(f'{W}rPr')

        # Character style
        if 'characterStyle' in run_data:
            etree.SubElement(rPr, f'{W}rStyle', {f'{W}val': run_data['characterStyle']})

        # Bold
        if run_data.get('bold'):
            etree.SubElement(rPr, f'{W}b')

        # Italic
        if run_data.get('italic'):
            etree.SubElement(rPr, f'{W}i')

        # Underline
        if 'underline' in run_data:
            val = run_data['underline']
            if val is True:
                val = 'single'
            etree.SubElement(rPr, f'{W}u', {f'{W}val': val})

        # Strike through
        if run_data.get('strike'):
            etree.SubElement(rPr, f'{W}strike')

        # Font
        if 'font' in run_data:
            font = run_data['font']
            etree.SubElement(rPr, f'{W}rFonts', {f'{W}ascii': font, f'{W}hAnsi': font})

        # Font size (convert from "12pt" to half-points)
        if 'size' in run_data:
            size_str = run_data['size']
            if isinstance(size_str, str) and size_str.endswith('pt'):
                size_pt = float(size_str[:-2])
                size_half_pt = int(size_pt * 2)
            else:
                size_half_pt = int(float(size_str) * 2)
            etree.SubElement(rPr, f'{W}sz', {f'{W}val': str(size_half_pt)})
            etree.SubElement(rPr, f'{W}szCs', {f'{W}val': str(size_half_pt)})

        # Color
        if 'color' in run_data:
            color = run_data['color']
            if color.startswith('#'):
                color = color[1:]
            etree.SubElement(rPr, f'{W}color', {f'{W}val': color})

        # Highlight
        if 'highlight' in run_data:
            etree.SubElement(rPr, f'{W}highlight', {f'{W}val': run_data['highlight']})

        return rPr

    def _build_table(self, table: dict) -> etree._Element:
        """Build a table element."""
        tbl = etree.Element(f'{W}tbl')

        # Table properties
        tblPr = self._build_table_properties(table.get('properties', {}))
        tbl.append(tblPr)

        # Table grid
        columns = table.get('columns', [])
        if columns:
            tblGrid = etree.SubElement(tbl, f'{W}tblGrid')
            for col in columns:
                gridCol = etree.SubElement(tblGrid, f'{W}gridCol')
                if 'width' in col:
                    gridCol.set(f'{W}w', str(col['width']))

        # Table rows
        for row_data in table.get('rows', []):
            tr = self._build_table_row(row_data)
            tbl.append(tr)

        return tbl

    def _build_table_properties(self, props: dict) -> etree._Element:
        """Build table properties element."""
        tblPr = etree.Element(f'{W}tblPr')

        # Table style
        if 'style' in props:
            etree.SubElement(tblPr, f'{W}tblStyle', {f'{W}val': props['style']})

        # Table width
        if 'width' in props:
            width = props['width']
            tblW = etree.SubElement(tblPr, f'{W}tblW')
            tblW.set(f'{W}w', str(width.get('value', '0')))
            tblW.set(f'{W}type', width.get('type', 'auto'))
        else:
            # Default width
            tblW = etree.SubElement(tblPr, f'{W}tblW')
            tblW.set(f'{W}w', '0')
            tblW.set(f'{W}type', 'auto')

        # Table borders
        if 'borders' in props:
            tblBorders = etree.SubElement(tblPr, f'{W}tblBorders')
            for border_name, border_props in props['borders'].items():
                border = etree.SubElement(tblBorders, f'{W}{border_name}')
                if 'style' in border_props:
                    border.set(f'{W}val', border_props['style'])
                if 'size' in border_props:
                    border.set(f'{W}sz', str(border_props['size']))
                if 'color' in border_props:
                    border.set(f'{W}color', border_props['color'])

        # Table look (for style application)
        tblLook = etree.SubElement(tblPr, f'{W}tblLook')
        tblLook.set(f'{W}val', '04A0')
        tblLook.set(f'{W}firstRow', '1')
        tblLook.set(f'{W}lastRow', '0')
        tblLook.set(f'{W}firstColumn', '1')
        tblLook.set(f'{W}lastColumn', '0')
        tblLook.set(f'{W}noHBand', '0')
        tblLook.set(f'{W}noVBand', '1')

        return tblPr

    def _build_table_row(self, row_data: dict) -> etree._Element:
        """Build a table row element."""
        tr = etree.Element(f'{W}tr')

        # Row properties
        if 'height' in row_data:
            trPr = etree.SubElement(tr, f'{W}trPr')
            etree.SubElement(trPr, f'{W}trHeight', {f'{W}val': str(row_data['height'])})

        # Cells
        for cell_data in row_data.get('cells', []):
            tc = self._build_table_cell(cell_data)
            tr.append(tc)

        return tr

    def _build_table_cell(self, cell_data: dict) -> etree._Element:
        """Build a table cell element."""
        tc = etree.Element(f'{W}tc')

        # Cell properties
        tcPr = etree.SubElement(tc, f'{W}tcPr')

        # Cell width
        if 'width' in cell_data:
            tcW = etree.SubElement(tcPr, f'{W}tcW')
            tcW.set(f'{W}w', str(cell_data['width']))
            tcW.set(f'{W}type', 'dxa')

        # Cell shading (background color)
        if 'fill' in cell_data:
            fill = cell_data['fill']
            if fill.startswith('#'):
                fill = fill[1:]
            shd = etree.SubElement(tcPr, f'{W}shd')
            shd.set(f'{W}val', 'clear')
            shd.set(f'{W}color', 'auto')
            shd.set(f'{W}fill', fill)

        # Vertical merge
        if 'vMerge' in cell_data:
            vMerge = etree.SubElement(tcPr, f'{W}vMerge')
            if cell_data['vMerge'] != 'continue':
                vMerge.set(f'{W}val', cell_data['vMerge'])

        # Grid span (horizontal merge)
        if 'gridSpan' in cell_data:
            etree.SubElement(tcPr, f'{W}gridSpan', {f'{W}val': str(cell_data['gridSpan'])})

        # Cell content
        if 'text' in cell_data:
            # Simple text content
            p = self._build_paragraph({'type': 'paragraph', 'text': cell_data['text']})
            tc.append(p)
        elif 'content' in cell_data:
            # Multiple paragraphs
            for item in cell_data['content']:
                if item.get('type') == 'paragraph':
                    p = self._build_paragraph(item)
                    tc.append(p)
        else:
            # Empty cell must have at least one paragraph
            p = self._build_paragraph({'type': 'paragraph', 'text': ''})
            tc.append(p)

        return tc

    def _build_styles(self) -> etree._Element:
        """Build word/styles.xml."""
        nsmap = {
            'w': NAMESPACES['w'],
            'r': NAMESPACES['r'],
        }
        styles = etree.Element(f'{W}styles', nsmap=nsmap)

        # Document defaults
        docDefaults = etree.SubElement(styles, f'{W}docDefaults')
        rPrDefault = etree.SubElement(docDefaults, f'{W}rPrDefault')
        rPr = etree.SubElement(rPrDefault, f'{W}rPr')
        etree.SubElement(rPr, f'{W}rFonts', {f'{W}ascii': 'Calibri', f'{W}hAnsi': 'Calibri'})
        etree.SubElement(rPr, f'{W}sz', {f'{W}val': '22'})
        etree.SubElement(rPr, f'{W}szCs', {f'{W}val': '22'})

        pPrDefault = etree.SubElement(docDefaults, f'{W}pPrDefault')
        pPr = etree.SubElement(pPrDefault, f'{W}pPr')
        etree.SubElement(pPr, f'{W}spacing', {f'{W}after': '160', f'{W}line': '259', f'{W}lineRule': 'auto'})

        # Add styles from the data
        style_defs = self.data.get('styles', {})
        for style_id, style_def in style_defs.items():
            style_elem = self._build_style_element(style_id, style_def)
            styles.append(style_elem)

        # Add required built-in styles if not present
        required_styles = ['Normal', 'Heading1', 'Heading2', 'Title', 'Header', 'Footer', 'TableGrid']
        for style_name in required_styles:
            if style_name not in style_defs:
                style_elem = self._get_default_style(style_name)
                if style_elem is not None:
                    styles.append(style_elem)

        return styles

    def _build_style_element(self, style_id: str, style_def: dict) -> etree._Element:
        """Build a style element from definition."""
        style = etree.Element(f'{W}style')
        style.set(f'{W}type', style_def.get('type', 'paragraph'))
        style.set(f'{W}styleId', style_id)

        # Style name
        if 'name' in style_def:
            etree.SubElement(style, f'{W}name', {f'{W}val': style_def['name']})

        # Based on
        if 'basedOn' in style_def:
            etree.SubElement(style, f'{W}basedOn', {f'{W}val': style_def['basedOn']})

        # Paragraph properties
        if 'paragraphProperties' in style_def:
            pPr = etree.SubElement(style, f'{W}pPr')
            pp = style_def['paragraphProperties']

            if 'spacing' in pp:
                spacing = etree.SubElement(pPr, f'{W}spacing')
                for attr, val in pp['spacing'].items():
                    spacing.set(f'{W}{attr}', str(val))

        # Run properties
        if 'runProperties' in style_def:
            rPr = etree.SubElement(style, f'{W}rPr')
            rp = style_def['runProperties']

            if rp.get('bold'):
                etree.SubElement(rPr, f'{W}b')
            if rp.get('italic'):
                etree.SubElement(rPr, f'{W}i')
            if 'size' in rp:
                size_str = rp['size']
                if isinstance(size_str, str) and size_str.endswith('pt'):
                    size_pt = float(size_str[:-2])
                    size_half_pt = int(size_pt * 2)
                else:
                    size_half_pt = int(float(size_str) * 2)
                etree.SubElement(rPr, f'{W}sz', {f'{W}val': str(size_half_pt)})
            if 'color' in rp:
                color = rp['color']
                if color.startswith('#'):
                    color = color[1:]
                etree.SubElement(rPr, f'{W}color', {f'{W}val': color})

        return style

    def _get_default_style(self, style_name: str) -> etree._Element | None:
        """Get a default style element for required styles."""
        style = etree.Element(f'{W}style')

        if style_name == 'Normal':
            style.set(f'{W}type', 'paragraph')
            style.set(f'{W}styleId', 'Normal')
            style.set(f'{W}default', '1')
            etree.SubElement(style, f'{W}name', {f'{W}val': 'Normal'})
            etree.SubElement(style, f'{W}qFormat')

        elif style_name == 'Heading1':
            style.set(f'{W}type', 'paragraph')
            style.set(f'{W}styleId', 'Heading1')
            etree.SubElement(style, f'{W}name', {f'{W}val': 'heading 1'})
            etree.SubElement(style, f'{W}basedOn', {f'{W}val': 'Normal'})
            etree.SubElement(style, f'{W}qFormat')
            pPr = etree.SubElement(style, f'{W}pPr')
            etree.SubElement(pPr, f'{W}spacing', {f'{W}before': '480', f'{W}after': '0'})
            rPr = etree.SubElement(style, f'{W}rPr')
            etree.SubElement(rPr, f'{W}b')
            etree.SubElement(rPr, f'{W}sz', {f'{W}val': '28'})
            etree.SubElement(rPr, f'{W}color', {f'{W}val': '365F91'})

        elif style_name == 'Heading2':
            style.set(f'{W}type', 'paragraph')
            style.set(f'{W}styleId', 'Heading2')
            etree.SubElement(style, f'{W}name', {f'{W}val': 'heading 2'})
            etree.SubElement(style, f'{W}basedOn', {f'{W}val': 'Normal'})
            etree.SubElement(style, f'{W}qFormat')
            pPr = etree.SubElement(style, f'{W}pPr')
            etree.SubElement(pPr, f'{W}spacing', {f'{W}before': '200', f'{W}after': '0'})
            rPr = etree.SubElement(style, f'{W}rPr')
            etree.SubElement(rPr, f'{W}b')
            etree.SubElement(rPr, f'{W}sz', {f'{W}val': '26'})
            etree.SubElement(rPr, f'{W}color', {f'{W}val': '4F81BD'})

        elif style_name == 'Title':
            style.set(f'{W}type', 'paragraph')
            style.set(f'{W}styleId', 'Title')
            etree.SubElement(style, f'{W}name', {f'{W}val': 'Title'})
            etree.SubElement(style, f'{W}basedOn', {f'{W}val': 'Normal'})
            etree.SubElement(style, f'{W}qFormat')
            pPr = etree.SubElement(style, f'{W}pPr')
            etree.SubElement(pPr, f'{W}spacing', {f'{W}after': '0', f'{W}line': '240', f'{W}lineRule': 'auto'})
            rPr = etree.SubElement(style, f'{W}rPr')
            etree.SubElement(rPr, f'{W}sz', {f'{W}val': '56'})
            etree.SubElement(rPr, f'{W}color', {f'{W}val': '17365D'})

        elif style_name == 'Header':
            style.set(f'{W}type', 'paragraph')
            style.set(f'{W}styleId', 'Header')
            etree.SubElement(style, f'{W}name', {f'{W}val': 'header'})
            etree.SubElement(style, f'{W}basedOn', {f'{W}val': 'Normal'})
            pPr = etree.SubElement(style, f'{W}pPr')
            etree.SubElement(pPr, f'{W}spacing', {f'{W}after': '0', f'{W}line': '240', f'{W}lineRule': 'auto'})

        elif style_name == 'Footer':
            style.set(f'{W}type', 'paragraph')
            style.set(f'{W}styleId', 'Footer')
            etree.SubElement(style, f'{W}name', {f'{W}val': 'footer'})
            etree.SubElement(style, f'{W}basedOn', {f'{W}val': 'Normal'})
            pPr = etree.SubElement(style, f'{W}pPr')
            etree.SubElement(pPr, f'{W}spacing', {f'{W}after': '0', f'{W}line': '240', f'{W}lineRule': 'auto'})

        elif style_name == 'TableGrid':
            style.set(f'{W}type', 'table')
            style.set(f'{W}styleId', 'TableGrid')
            etree.SubElement(style, f'{W}name', {f'{W}val': 'Table Grid'})
            etree.SubElement(style, f'{W}basedOn', {f'{W}val': 'TableNormal'})
            tblPr = etree.SubElement(style, f'{W}tblPr')
            tblBorders = etree.SubElement(tblPr, f'{W}tblBorders')
            for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                border = etree.SubElement(tblBorders, f'{W}{border_name}')
                border.set(f'{W}val', 'single')
                border.set(f'{W}sz', '4')
                border.set(f'{W}space', '0')
                border.set(f'{W}color', 'auto')

        else:
            return None

        return style

    def _build_core_properties(self) -> etree._Element:
        """Build docProps/core.xml."""
        nsmap = {
            'cp': NAMESPACES['cp'],
            'dc': NAMESPACES['dc'],
            'dcterms': NAMESPACES['dcterms'],
            'xsi': NAMESPACES['xsi'],
        }
        props = etree.Element(f'{CP}coreProperties', nsmap=nsmap)

        metadata = self.data.get('metadata', {}) or {}

        # Title
        if 'title' in metadata:
            title = etree.SubElement(props, f'{DC}title')
            title.text = metadata['title']

        # Author
        if 'author' in metadata:
            creator = etree.SubElement(props, f'{DC}creator')
            creator.text = metadata['author']

        # Created date
        if 'created' in metadata:
            created = etree.SubElement(props, f'{DCTERMS}created')
            created.set(f'{XSI}type', 'dcterms:W3CDTF')
            created.text = metadata['created']

        # Modified date
        if 'modified' in metadata:
            modified = etree.SubElement(props, f'{DCTERMS}modified')
            modified.set(f'{XSI}type', 'dcterms:W3CDTF')
            modified.text = metadata['modified']

        return props

    def _build_settings(self) -> etree._Element:
        """Build word/settings.xml."""
        nsmap = {
            'w': NAMESPACES['w'],
        }
        settings = etree.Element(f'{W}settings', nsmap=nsmap)

        # Default tab stop
        etree.SubElement(settings, f'{W}defaultTabStop', {f'{W}val': '720'})

        # Character spacing control
        etree.SubElement(settings, f'{W}characterSpacingControl', {f'{W}val': 'doNotCompress'})

        return settings


def compile_docx(data: dict | str | Path, output_path: str | Path):
    """
    Compile a YAML structure (or file) into a DOCX file.

    Args:
        data: Dictionary, YAML string, or path to YAML file
        output_path: Path to write the output DOCX file
    """
    # Handle different input types
    if isinstance(data, (str, Path)):
        path = Path(data)
        if path.exists():
            with open(path, 'r', encoding='utf-8') as f:
                data = yaml.safe_load(f)
        else:
            # Assume it's a YAML string
            data = yaml.safe_load(data)

    compiler = DocxCompiler(data)
    compiler.compile(output_path)


if __name__ == '__main__':
    import sys

    if len(sys.argv) < 3:
        print("Usage: python compile.py <input.yaml> <output.docx>")
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2]

    compile_docx(input_file, output_file)
    print(f"Compiled: {output_file}")
