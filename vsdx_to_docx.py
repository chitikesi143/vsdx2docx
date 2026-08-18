#!/usr/bin/env python3
"""
vsdx_to_docx.py

A Python utility to convert Microsoft Visio (.vsdx) diagrams into Microsoft Word (.docx) documents.
It parses diagram elements, text content, and shape connections using the open-source `vsdx` library,
optionally renders pages as high-resolution images (using Microsoft Visio COM automation on Windows or
Aspose.Diagram), and formats them into a clean, premium Word document using `python-docx`.
"""

import os
import sys
import argparse
import tempfile
import shutil
from pathlib import Path

# Third-party imports
try:
    from vsdx import VisioFile
except ImportError:
    print("Error: The 'vsdx' library is not installed. Please install it using: pip install vsdx", file=sys.stderr)
    sys.exit(1)

try:
    from docx import Document
    from docx.shared import Inches, RGBColor, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
except ImportError:
    print("Error: The 'python-docx' library is not installed. Please install it using: pip install python-docx", file=sys.stderr)
    sys.exit(1)


# Helper function to set table cell background color (shading)
def set_cell_shading(cell, color_hex):
    """Applies background shading to a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)


# Helper function to format header cells
def format_header_cell(cell, text, bg_color="1F4E79"):
    """Formats a table header cell with background shading, centered bold white text."""
    cell.text = ""  # Clear default paragraph
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.bold = True
    run.font.color.rgb = RGBColor(255, 255, 255)
    run.font.size = Pt(10.5)
    set_cell_shading(cell, bg_color)


def check_visio_com_available():
    """Checks if Microsoft Visio is installed and can be controlled via COM."""
    if os.name != 'nt':
        return False
    try:
        import win32com.client
        # Try a quick dry run to see if Visio registry class exists
        visio = win32com.client.Dispatch("Visio.Application")
        visio.Quit()
        return True
    except Exception:
        return False


def render_pages_with_visio_com(vsdx_path, output_dir):
    """
    Renders pages of a Visio document into SVG images using Microsoft Visio COM automation.
    Requires Windows and Microsoft Visio to be installed.
    """
    vsdx_abs = os.path.abspath(vsdx_path)
    rendered_images = []

    print("[Renderer] Initializing Microsoft Visio COM Automation...")
    try:
        import win32com.client
        visio = win32com.client.Dispatch("Visio.Application")
        visio.Visible = False
        visio.ScreenUpdating = False
    except Exception as e:
        print(f"[Renderer Warning] Could not start Microsoft Visio: {e}")
        return []

    try:
        print(f"[Renderer] Opening Visio document: {vsdx_abs}")
        doc = visio.Documents.Open(vsdx_abs)
        
        for i, page in enumerate(doc.Pages):
            page_name = page.Name
            image_name = f"page_{i + 1}_{page_name.replace(' ', '_')}.svg"
            image_path = os.path.join(output_dir, image_name)
            image_abs = os.path.abspath(image_path)
            
            print(f"[Renderer] Exporting page '{page_name}' to {image_name}...")
            # Export to SVG
            page.Export(image_abs)
            rendered_images.append((page_name, image_abs))
            
        doc.Close()
    except Exception as e:
        print(f"[Renderer Error] Error during COM export: {e}")
    finally:
        visio.Quit()
        print("[Renderer] Closed Microsoft Visio.")
        
    return rendered_images


def render_pages_with_aspose(vsdx_path, output_dir):
    """
    Renders pages of a Visio document into SVG images using Aspose.Diagram.
    Note: Aspose.Diagram is commercial and adds evaluation watermarks if unlicensed.
    """
    try:
        import aspose.diagram as ad
    except ImportError:
        return []

    print("[Renderer] Aspose.Diagram library detected. Attempting rendering...")
    rendered_images = []
    try:
        diagram = ad.Diagram(vsdx_path)
        options = ad.saving.ImageSaveOptions(ad.SaveFileFormat.SVG)
        
        for i in range(len(diagram.pages)):
            page = diagram.pages[i]
            page_name = page.name
            image_name = f"page_{i + 1}_{page_name.replace(' ', '_')}.svg"
            image_path = os.path.join(output_dir, image_name)
            
            print(f"[Renderer] Aspose: Exporting page '{page_name}' to {image_name}...")
            # Set the page index to render
            options.page_index = i
            diagram.save(image_path, options)
            rendered_images.append((page_name, os.path.abspath(image_path)))
            
    except Exception as e:
        print(f"[Renderer Warning] Aspose.Diagram rendering failed: {e}")
        return []
        
    return rendered_images


def extract_visio_structure(vsdx_path):
    """
    Parses pages, shapes, texts, and connections from the vsdx file in pure Python.
    Returns a dictionary of structured page content.
    """
    print(f"[Parser] Extracting textual structure from '{vsdx_path}'...")
    structure_data = []

    with VisioFile(vsdx_path) as vis:
        for page_idx, page in enumerate(vis.pages):
            page_name = page.name or f"Page {page_idx + 1}"
            print(f"[Parser] Parsing page: {page_name}...")
            
            # Find all shapes on this page (recursively)
            all_shapes = page.all_shapes
            
            # Identify connector shapes from page connections
            connector_ids = set()
            connector_map = {}
            for conn in page.connects:
                conn_id = conn.from_id
                connector_ids.add(conn_id)
                if conn_id not in connector_map:
                    connector_map[conn_id] = []
                connector_map[conn_id].append(conn)

            # Process content shapes (non-connectors that have text or name)
            content_shapes = []
            for shape in all_shapes:
                shape_id = shape.ID
                if shape_id in connector_ids:
                    continue  # Handle connectors separately
                
                text_content = shape.text.strip() if shape.text else ""
                shape_name = shape.shape_name or f"Shape {shape_id}"
                shape_type = shape.shape_type or "Shape"
                
                # We skip shapes that are completely empty of text/name and don't represent structural items
                if not text_content and not shape.shape_name:
                    continue
                    
                content_shapes.append({
                    'id': shape_id,
                    'name': shape_name,
                    'type': shape_type,
                    'text': text_content
                })

            # Process flow connections
            connections = []
            for conn_id, conns in connector_map.items():
                connector_shape = page.find_shape_by_id(conn_id)
                connector_text = connector_shape.text.strip() if connector_shape and connector_shape.text else ""
                connector_name = connector_shape.shape_name if connector_shape else f"Line {conn_id}"
                
                source_id = None
                dest_id = None
                
                # Check for standard BeginX (start) and EndX (end) terminals
                for c in conns:
                    if c.from_rel == 'BeginX':
                        source_id = c.to_id
                    elif c.from_rel == 'EndX':
                        dest_id = c.to_id
                
                # Fallback if terminals aren't named standardly
                if len(conns) == 2 and (source_id is None or dest_id is None):
                    source_id = conns[0].to_id
                    dest_id = conns[1].to_id
                
                source_shape = page.find_shape_by_id(source_id) if source_id else None
                dest_shape = page.find_shape_by_id(dest_id) if dest_id else None
                
                # Format textual labels for connected shapes
                source_lbl = f"[{source_id}] {source_shape.text.strip()}" if source_shape and source_shape.text.strip() else \
                             (f"[{source_id}] {source_shape.shape_name}" if source_shape else f"Shape {source_id}")
                             
                dest_lbl = f"[{dest_id}] {dest_shape.text.strip()}" if dest_shape and dest_shape.text.strip() else \
                           (f"[{dest_id}] {dest_shape.shape_name}" if dest_shape else f"Shape {dest_id}")
                
                connections.append({
                    'connector_id': conn_id,
                    'connector_name': connector_name,
                    'connector_text': connector_text,
                    'source_id': source_id,
                    'source_label': source_lbl,
                    'dest_id': dest_id,
                    'dest_label': dest_lbl
                })

            structure_data.append({
                'page_name': page_name,
                'shapes': content_shapes,
                'connections': connections
            })
            
    return structure_data


def build_docx_document(vsdx_basename, structure_data, image_map, output_docx_path):
    """
    Creates a formatted, premium Word document from the parsed Visio structure
    and optional page images.
    """
    print(f"[DocxBuilder] Building word document: '{output_docx_path}'...")
    doc = Document()
    
    # 1. Custom document styling
    # Set standard margins (1 inch on all sides)
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    # Base font setup
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)
    font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    # 2. Add Title Section
    title_p = doc.add_paragraph()
    title_run = title_p.add_run("Visio Diagram Conversion Report")
    title_run.font.name = 'Calibri Light'
    title_run.font.size = Pt(26)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79) # Deep Navy
    title_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_p.paragraph_format.space_after = Pt(2)

    subtitle_p = doc.add_paragraph()
    subtitle_run = subtitle_p.add_run(f"Source Diagram: {vsdx_basename}")
    subtitle_run.font.size = Pt(12)
    subtitle_run.font.italic = True
    subtitle_run.font.color.rgb = RGBColor(0x7F, 0x8C, 0x8D) # Slate Gray
    subtitle_p.paragraph_format.space_after = Pt(24)

    # Add a horizontal rule
    p_hr = doc.add_paragraph()
    p_hr_border = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="1" w:color="D3D3D3"/></w:pBdr>')
    p_hr._p.get_or_add_pPr().append(p_hr_border)
    p_hr.paragraph_format.space_after = Pt(24)

    # 3. Process Pages
    for idx, page_data in enumerate(structure_data):
        page_name = page_data['page_name']
        
        # Add page break before every page except the first
        if idx > 0:
            doc.add_page_break()
            
        # Page Title (H1)
        h1 = doc.add_heading(level=1)
        h1_run = h1.add_run(f"Page: {page_name}")
        h1_run.font.name = 'Calibri Light'
        h1_run.font.size = Pt(18)
        h1_run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
        h1.paragraph_format.space_before = Pt(12)
        h1.paragraph_format.space_after = Pt(12)
        h1.paragraph_format.keep_with_next = True

        # Embed Image if rendered
        image_path = image_map.get(page_name)
        if image_path and os.path.exists(image_path):
            img_p = doc.add_paragraph()
            img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            img_p.paragraph_format.space_before = Pt(12)
            img_p.paragraph_format.space_after = Pt(6)
            
            # Add picture, fit width (6 inches maximum to fit within 8.5" width minus margins)
            img_p.add_run().add_picture(image_path, width=Inches(6.0))
            
            # Caption
            caption_p = doc.add_paragraph()
            caption_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            caption_run = caption_p.add_run(f"Figure: Visual layout of page '{page_name}'")
            caption_run.font.size = Pt(9.5)
            caption_run.font.italic = True
            caption_run.font.color.rgb = RGBColor(0x7F, 0x8C, 0x8D)
            caption_p.paragraph_format.space_after = Pt(18)

        # Shapes & Text Section (H2)
        h2_shapes = doc.add_heading(level=2)
        h2_shapes_run = h2_shapes.add_run("Text & Diagram Elements")
        h2_shapes_run.font.size = Pt(14)
        h2_shapes_run.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
        h2_shapes.paragraph_format.space_before = Pt(12)
        h2_shapes.paragraph_format.space_after = Pt(6)
        h2_shapes.paragraph_format.keep_with_next = True

        shapes = page_data['shapes']
        if shapes:
            # Create Shapes Table: ID, Name, Type, Text
            table = doc.add_table(rows=1, cols=4)
            table.autofit = False
            
            # Style header
            hdr_cells = table.rows[0].cells
            format_header_cell(hdr_cells[0], "ID")
            format_header_cell(hdr_cells[1], "Shape Name")
            format_header_cell(hdr_cells[2], "Type")
            format_header_cell(hdr_cells[3], "Text Content")
            
            # Width specifications
            col_widths = [Inches(0.6), Inches(1.8), Inches(1.2), Inches(2.9)]
            for row in table.rows:
                for col_idx, width in enumerate(col_widths):
                    row.cells[col_idx].width = width

            # Populate table data
            for r_idx, s in enumerate(shapes):
                row_cells = table.add_row().cells
                # Keep widths correct
                for col_idx, width in enumerate(col_widths):
                    row_cells[col_idx].width = width
                    
                row_cells[0].text = str(s['id'])
                row_cells[1].text = s['name']
                row_cells[2].text = s['type']
                row_cells[3].text = s['text']
                
                # Apply row shading (zebra striping)
                bg_color = "F2F4F7" if r_idx % 2 == 0 else "FFFFFF"
                for cell in row_cells:
                    set_cell_shading(cell, bg_color)
                    
            doc.add_paragraph().paragraph_format.space_after = Pt(12)
        else:
            p = doc.add_paragraph()
            p.add_run("No textual elements detected on this page.").font.italic = True
            p.paragraph_format.space_after = Pt(12)

        # Flow & Connections Section (H2)
        h2_flow = doc.add_heading(level=2)
        h2_flow_run = h2_flow.add_run("Flow & Logical Connections")
        h2_flow_run.font.size = Pt(14)
        h2_flow_run.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
        h2_flow.paragraph_format.space_before = Pt(12)
        h2_flow.paragraph_format.space_after = Pt(6)
        h2_flow.paragraph_format.keep_with_next = True

        connections = page_data['connections']
        if connections:
            # Create Connections Table: Source Shape, Connection Line, Target Shape
            conn_table = doc.add_table(rows=1, cols=3)
            conn_table.autofit = False
            
            hdr_cells = conn_table.rows[0].cells
            format_header_cell(hdr_cells[0], "Source Element")
            format_header_cell(hdr_cells[1], "Connector Line / Label")
            format_header_cell(hdr_cells[2], "Target Element")
            
            col_widths = [Inches(2.5), Inches(1.5), Inches(2.5)]
            for row in conn_table.rows:
                for col_idx, width in enumerate(col_widths):
                    row.cells[col_idx].width = width

            for r_idx, conn in enumerate(connections):
                row_cells = conn_table.add_row().cells
                for col_idx, width in enumerate(col_widths):
                    row_cells[col_idx].width = width
                    
                row_cells[0].text = conn['source_label']
                
                # Connector cell combines shape label/name and text
                conn_lbl = conn['connector_text'] if conn['connector_text'] else conn['connector_name']
                row_cells[1].text = f"── {conn_lbl} ──>"
                row_cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
                row_cells[2].text = conn['dest_label']
                
                bg_color = "F2F4F7" if r_idx % 2 == 0 else "FFFFFF"
                for cell in row_cells:
                    set_cell_shading(cell, bg_color)
                    
            doc.add_paragraph().paragraph_format.space_after = Pt(12)
        else:
            p = doc.add_paragraph()
            p.add_run("No logical connection pathways detected on this page.").font.italic = True
            p.paragraph_format.space_after = Pt(12)

    doc.save(output_docx_path)
    print(f"[DocxBuilder] Document successfully built and saved to '{output_docx_path}'.")


def main():
    parser = argparse.ArgumentParser(
        description="Convert Microsoft Visio (.vsdx) files into professional Word (.docx) documents."
    )
    parser.add_argument("input_vsdx", help="Path to the source .vsdx Visio diagram file")
    parser.add_argument("output_docx", help="Path to the destination .docx Word file")
    parser.add_argument(
        "--no-images",
        action="store_true",
        help="Skip attempting to render and embed visual diagrams (text & structures only)"
    )
    parser.add_argument(
        "--aspose",
        action="store_true",
        help="Force using Aspose.Diagram for rendering images (if installed)"
    )
    parser.add_argument(
        "--visio-com",
        action="store_true",
        help="Force using MS Visio COM automation for rendering images (Windows only)"
    )

    args = parser.parse_args()

    vsdx_path = args.input_vsdx
    docx_path = args.output_docx

    if not os.path.exists(vsdx_path):
        print(f"Error: Input file '{vsdx_path}' does not exist.", file=sys.stderr)
        sys.exit(1)

    temp_dir = None
    image_map = {}

    # Check for rendering if not bypassed
    if not args.no_images:
        temp_dir = tempfile.mkdtemp(prefix="visio_render_")
        rendered_images = []
        
        # Decide which renderer to try
        if args.aspose:
            rendered_images = render_pages_with_aspose(vsdx_path, temp_dir)
        elif args.visio_com:
            rendered_images = render_pages_with_visio_com(vsdx_path, temp_dir)
        else:
            # Auto-detection sequence
            # 1. Try COM Automation on Windows first
            if os.name == 'nt' and check_visio_com_available():
                rendered_images = render_pages_with_visio_com(vsdx_path, temp_dir)
            
            # 2. Try Aspose.Diagram as fallback if importable
            if not rendered_images:
                rendered_images = render_pages_with_aspose(vsdx_path, temp_dir)

        if rendered_images:
            image_map = {page_name: img_path for page_name, img_path in rendered_images}
            print(f"[Renderer] Successfully rendered {len(image_map)} page diagrams.")
        else:
            print("[Renderer Warning] Could not render diagrams visually. "
                  "Continuing with structural and text extraction only.")
            
    try:
        # Extract shapes and flow connections using open-source vsdx library
        vsdx_structure = extract_visio_structure(vsdx_path)
        
        # Assemble docx report
        vsdx_basename = os.path.basename(vsdx_path)
        build_docx_document(vsdx_basename, vsdx_structure, image_map, docx_path)
        
        print("\nConversion successfully completed!")
        
    finally:
        # Cleanup temporary image directory
        if temp_dir and os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
            print("[Cleanup] Removed temporary files.")


if __name__ == "__main__":
    main()
