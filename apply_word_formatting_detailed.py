import json
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_UNDERLINE
from docx.enum.dml import MSO_THEME_COLOR_INDEX
from docx.oxml.shared import OxmlElement, qn


def load_detailed_formatting_info(json_path):
    """Load detailed formatting information from JSON file."""
    with open(json_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def apply_complete_font_formatting(run, font_info):
    """Apply ALL font properties to a run - Format Painter level detail."""
    try:
        # Basic font properties
        if font_info.get('name'):
            run.font.name = font_info['name']
        if font_info.get('size'):
            run.font.size = Pt(float(font_info['size']))

        # Font style properties
        if font_info.get('bold') is not None:
            run.font.bold = font_info['bold']
        if font_info.get('italic') is not None:
            run.font.italic = font_info['italic']

        # Underline
        if font_info.get('underline') and font_info['underline'] != 'None':
            underline_map = {
                'WD_UNDERLINE.SINGLE': WD_UNDERLINE.SINGLE,
                'WD_UNDERLINE.DOUBLE': WD_UNDERLINE.DOUBLE,
                'WD_UNDERLINE.THICK': WD_UNDERLINE.THICK,
                'WD_UNDERLINE.DOTTED': WD_UNDERLINE.DOTTED,
                'WD_UNDERLINE.DASHED': WD_UNDERLINE.DASHED,
                'WD_UNDERLINE.DOT_DASH': WD_UNDERLINE.DOT_DASH,
                'WD_UNDERLINE.DOT_DOT_DASH': WD_UNDERLINE.DOT_DOT_DASH,
                'WD_UNDERLINE.WAVY': WD_UNDERLINE.WAVY,
            }
            underline = underline_map.get(font_info['underline'], WD_UNDERLINE.SINGLE)
            run.font.underline = underline

        # Advanced font properties
        if font_info.get('all_caps') is not None:
            run.font.all_caps = font_info['all_caps']
        if font_info.get('small_caps') is not None:
            run.font.small_caps = font_info['small_caps']
        if font_info.get('strike') is not None:
            run.font.strike = font_info['strike']
        if font_info.get('double_strike') is not None:
            run.font.double_strike = font_info['double_strike']
        if font_info.get('subscript') is not None:
            run.font.subscript = font_info['subscript']
        if font_info.get('superscript') is not None:
            run.font.superscript = font_info['superscript']
        if font_info.get('shadow') is not None:
            run.font.shadow = font_info['shadow']
        if font_info.get('outline') is not None:
            run.font.outline = font_info['outline']
        if font_info.get('emboss') is not None:
            run.font.emboss = font_info['emboss']
        if font_info.get('imprint') is not None:
            run.font.imprint = font_info['imprint']
        if font_info.get('hidden') is not None:
            run.font.hidden = font_info['hidden']

        # Color properties
        if font_info.get('color') and font_info['color'] != 'None':
            try:
                if font_info['color'].startswith('#'):
                    color_hex = font_info['color'][1:]
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)
                elif 'RGBColor' in font_info['color']:
                    # Parse RGBColor format
                    rgb_str = font_info['color']
                    if '(' in rgb_str and ')' in rgb_str:
                        rgb_values = rgb_str.split('(')[1].split(')')[0].split(',')
                        if len(rgb_values) == 3:
                            r, g, b = [int(x.strip()) for x in rgb_values]
                            run.font.color.rgb = RGBColor(r, g, b)
            except:
                pass  # Invalid color format, skip

        # Highlight color
        if font_info.get('highlight_color') and font_info['highlight_color'] != 'None':
            try:
                # Map highlight colors
                highlight_map = {
                    'YELLOW': MSO_THEME_COLOR_INDEX.ACCENT_1,
                    'BRIGHT_GREEN': MSO_THEME_COLOR_INDEX.ACCENT_2,
                    'TURQUOISE': MSO_THEME_COLOR_INDEX.ACCENT_3,
                    'PINK': MSO_THEME_COLOR_INDEX.ACCENT_4,
                    'BLUE': MSO_THEME_COLOR_INDEX.ACCENT_5,
                    'RED': MSO_THEME_COLOR_INDEX.ACCENT_6,
                }
                highlight = highlight_map.get(font_info['highlight_color'].upper())
                if highlight:
                    run.font.highlight_color = highlight
            except:
                pass

        # Character spacing and kerning
        if font_info.get('character_spacing'):
            try:
                run.font.character_spacing = Pt(float(font_info['character_spacing']))
            except:
                pass

        if font_info.get('kerning'):
            try:
                run.font.kerning = Pt(float(font_info['kerning']))
            except:
                pass

    except Exception as e:
        print(f"Warning: Could not apply some font properties: {e}")


def apply_complete_paragraph_formatting(paragraph, para_info):
    """Apply ALL paragraph formatting properties."""
    try:
        para_format = paragraph.paragraph_format

        # Alignment
        if para_info.get('alignment'):
            alignment_map = {
                'WD_ALIGN_PARAGRAPH.LEFT': WD_ALIGN_PARAGRAPH.LEFT,
                'WD_ALIGN_PARAGRAPH.CENTER': WD_ALIGN_PARAGRAPH.CENTER,
                'WD_ALIGN_PARAGRAPH.RIGHT': WD_ALIGN_PARAGRAPH.RIGHT,
                'WD_ALIGN_PARAGRAPH.JUSTIFY': WD_ALIGN_PARAGRAPH.JUSTIFY,
                'WD_ALIGN_PARAGRAPH.DISTRIBUTE': WD_ALIGN_PARAGRAPH.DISTRIBUTE,
            }
            alignment = alignment_map.get(para_info['alignment'])
            if alignment:
                para_format.alignment = alignment

        # Indentation
        if para_info.get('left_indent') is not None:
            para_format.left_indent = Inches(float(para_info['left_indent']))
        if para_info.get('right_indent') is not None:
            para_format.right_indent = Inches(float(para_info['right_indent']))
        if para_info.get('first_line_indent') is not None:
            para_format.first_line_indent = Inches(float(para_info['first_line_indent']))

        # Spacing
        if para_info.get('space_before') is not None:
            para_format.space_before = Pt(float(para_info['space_before']))
        if para_info.get('space_after') is not None:
            para_format.space_after = Pt(float(para_info['space_after']))
        if para_info.get('line_spacing') is not None:
            para_format.line_spacing = float(para_info['line_spacing'])

        # Pagination control
        if para_info.get('keep_together') is not None:
            para_format.keep_together = para_info['keep_together']
        if para_info.get('keep_with_next') is not None:
            para_format.keep_with_next = para_info['keep_with_next']
        if para_info.get('page_break_before') is not None:
            para_format.page_break_before = para_info['page_break_before']
        if para_info.get('widow_control') is not None:
            para_format.widow_control = para_info['widow_control']

        # Tab stops
        if para_info.get('tab_stops'):
            # Clear existing tabs
            para_format.tab_stops.clear_all()

            # Add new tabs
            for tab_info in para_info['tab_stops']:
                try:
                    position = Inches(float(tab_info['position']))
                    para_format.tab_stops.add_tab_stop(position)
                except:
                    pass

    except Exception as e:
        print(f"Warning: Could not apply some paragraph properties: {e}")


def apply_document_settings_detailed(doc, formatting_info):
    """Apply detailed document-level settings."""
    doc_settings = formatting_info.get('document_settings', {})

    if doc.sections:
        section = doc.sections[0]

        # Page settings
        if doc_settings.get('page_width'):
            section.page_width = Inches(float(doc_settings['page_width']))
        if doc_settings.get('page_height'):
            section.page_height = Inches(float(doc_settings['page_height']))

        # Margins
        if doc_settings.get('left_margin') is not None:
            section.left_margin = Inches(float(doc_settings['left_margin']))
        if doc_settings.get('right_margin') is not None:
            section.right_margin = Inches(float(doc_settings['right_margin']))
        if doc_settings.get('top_margin') is not None:
            section.top_margin = Inches(float(doc_settings['top_margin']))
        if doc_settings.get('bottom_margin') is not None:
            section.bottom_margin = Inches(float(doc_settings['bottom_margin']))

        # Header/footer distances
        if doc_settings.get('header_distance') is not None:
            section.header_distance = Inches(float(doc_settings['header_distance']))
        if doc_settings.get('footer_distance') is not None:
            section.footer_distance = Inches(float(doc_settings['footer_distance']))

        # Gutter
        if doc_settings.get('gutter') is not None:
            try:
                section.gutter = Inches(float(doc_settings['gutter']))
            except:
                pass

        # Orientation
        if doc_settings.get('orientation') == 'landscape':
            section.orientation = 1
        else:
            section.orientation = 0


def create_formatted_document_detailed(formatting_info, content_data, output_path):
    """
    Create a new document with COMPLETE formatting applied.

    Args:
        formatting_info (dict): Detailed formatting information
        content_data (list): List of content items with detailed formatting specifications
        output_path (str): Path to save the new document
    """
    doc = Document()

    # Apply document settings
    apply_document_settings_detailed(doc, formatting_info)

    # Get formatting combinations for reuse
    formatting_combinations = formatting_info.get('unique_formatting_combinations', {})
    paragraph_formats = formatting_info.get('paragraph_formats_detailed', [])

    # Create mapping of formatting signatures to actual formatting
    format_map = {}
    for combo_key, combo_info in formatting_combinations.items():
        format_map[combo_key] = {
            'font': combo_info.get('font_details', {}),
            'paragraph': combo_info.get('paragraph_details', {})
        }

    # Process content
    for content_item in content_data:
        text = content_item.get('text', '')

        # Determine formatting to apply
        if 'formatting_signature' in content_item:
            # Use specific formatting combination
            signature = content_item['formatting_signature']
            if signature in format_map:
                font_format = format_map[signature]['font']
                para_format = format_map[signature]['paragraph']
            else:
                font_format = {}
                para_format = {}
        elif 'style_name' in content_item:
            # Find formatting from original paragraphs with this style
            font_format = {}
            para_format = {}
            for para_info in paragraph_formats:
                if para_info.get('style_name') == content_item['style_name']:
                    para_format = para_info.get('paragraph_format_complete', {})
                    if para_info.get('runs_detailed'):
                        font_format = para_info['runs_detailed'][0].get('font_complete', {})
                    break
        elif 'font_details' in content_item:
            # Use explicitly provided formatting
            font_format = content_item.get('font_details', {})
            para_format = content_item.get('paragraph_details', {})
        else:
            # Use document defaults
            defaults = formatting_info.get('document_defaults', {})
            font_format = defaults.get('default_font', {})
            para_format = defaults.get('default_paragraph', {})

        # Create paragraph
        paragraph = doc.add_paragraph()

        # Apply paragraph formatting
        if para_format:
            apply_complete_paragraph_formatting(paragraph, para_format)

        # Apply style if specified
        if content_item.get('style_name'):
            try:
                paragraph.style = content_item['style_name']
            except:
                pass  # Style doesn't exist, manual formatting will be applied

        # Add text with font formatting
        if text:
            run = paragraph.add_run(text)
            if font_format:
                apply_complete_font_formatting(run, font_format)

    doc.save(output_path)
    print(f"✅ Document created with detailed formatting: {output_path}")


def create_font_showcase_document(formatting_info, output_path):
    """Create a document showcasing every font and formatting combination found."""
    doc = Document()

    # Apply document settings
    apply_document_settings_detailed(doc, formatting_info)

    # Title
    title = doc.add_paragraph("COMPLETE FONT & FORMATTING SHOWCASE")
    title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.bold = True
    title.runs[0].font.size = Pt(18)

    doc.add_paragraph()

    # Show all fonts used
    all_fonts = formatting_info.get('all_fonts_used', {})

    for font_name, usage_info in sorted(all_fonts.items(), key=lambda x: x[1]['count'], reverse=True):
        # Font header
        header = doc.add_paragraph(f"Font: {font_name} (used {usage_info['count']} times)")
        header.runs[0].font.bold = True
        header.runs[0].font.size = Pt(14)

        # Show each size used
        for size in usage_info.get('sizes_used', []):
            size_para = doc.add_paragraph()
            size_text = f"Size {size}pt: The quick brown fox jumps over the lazy dog. 1234567890"
            run = size_para.add_run(size_text)
            run.font.name = font_name
            run.font.size = Pt(float(size))

        # Show style variations
        for style_combo in usage_info.get('styles_used', []):
            style_para = doc.add_paragraph()
            style_text = f"Style {style_combo}: The quick brown fox jumps over the lazy dog."
            run = style_para.add_run(style_text)
            run.font.name = font_name
            if usage_info.get('sizes_used'):
                run.font.size = Pt(float(usage_info['sizes_used'][0]))

            # Apply style combinations
            if 'B' in style_combo:
                run.font.bold = True
            if 'I' in style_combo:
                run.font.italic = True
            if 'U' in style_combo:
                run.font.underline = WD_UNDERLINE.SINGLE

        # Show colors used
        for color in usage_info.get('colors_used', []):
            if color and color != 'None':
                color_para = doc.add_paragraph()
                color_text = f"Color {color}: The quick brown fox jumps over the lazy dog."
                run = color_para.add_run(color_text)
                run.font.name = font_name
                if usage_info.get('sizes_used'):
                    run.font.size = Pt(float(usage_info['sizes_used'][0]))

                # Apply color
                try:
                    if color.startswith('#'):
                        color_hex = color[1:]
                        r = int(color_hex[0:2], 16)
                        g = int(color_hex[2:4], 16)
                        b = int(color_hex[4:6], 16)
                        run.font.color.rgb = RGBColor(r, g, b)
                except:
                    pass

        doc.add_paragraph()  # Space between fonts

    # Show top formatting combinations
    doc.add_paragraph("TOP FORMATTING COMBINATIONS")
    combinations = formatting_info.get('unique_formatting_combinations', {})
    sorted_combos = sorted(combinations.items(), key=lambda x: x[1]['count'], reverse=True)[:10]

    for i, (combo_key, combo_info) in enumerate(sorted_combos, 1):
        combo_para = doc.add_paragraph()
        font_details = combo_info['font_details']
        combo_text = f"{i}. Used {combo_info['count']} times: The quick brown fox jumps over the lazy dog."

        run = combo_para.add_run(combo_text)
        apply_complete_font_formatting(run, font_details)

    doc.save(output_path)
    print(f"✅ Font showcase document created: {output_path}")


def clone_document_formatting(source_formatting_json, target_text_file, output_docx):
    """
    Clone exact formatting from source document and apply to new text content.
    This is the closest thing to Format Painter for entire documents.
    """
    # Load formatting
    formatting_info = load_detailed_formatting_info(source_formatting_json)

    # Read target text
    with open(target_text_file, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    # Get the most common formatting combination
    combinations = formatting_info.get('unique_formatting_combinations', {})
    if combinations:
        most_common = max(combinations.items(), key=lambda x: x[1]['count'])
        default_font = most_common[1]['font_details']
        default_para = most_common[1]['paragraph_details']
    else:
        default_font = formatting_info.get('document_defaults', {}).get('default_font', {})
        default_para = formatting_info.get('document_defaults', {}).get('default_paragraph', {})

    # Create content data
    content_data = []
    for line in lines:
        line = line.strip()
        if line:
            content_data.append({
                'text': line,
                'font_details': default_font,
                'paragraph_details': default_para
            })

    # Create document
    create_formatted_document_detailed(formatting_info, content_data, output_docx)
    print(f"✅ Text formatted with cloned formatting: {output_docx}")


def apply_formatting_to_existing_docx(source_formatting_json, target_docx, output_docx):
    """
    Apply extracted formatting to an existing Word document.
    This reads the existing document content and applies the source formatting.
    """
    # Load formatting
    formatting_info = load_detailed_formatting_info(source_formatting_json)

    # Read existing document
    existing_doc = Document(target_docx)

    # Get the most common formatting combination as default
    combinations = formatting_info.get('unique_formatting_combinations', {})
    if combinations:
        most_common = max(combinations.items(), key=lambda x: x[1]['count'])
        default_font = most_common[1]['font_details']
        default_para = most_common[1]['paragraph_details']
    else:
        default_font = formatting_info.get('document_defaults', {}).get('default_font', {})
        default_para = formatting_info.get('document_defaults', {}).get('default_paragraph', {})

    # Extract content from existing document
    content_data = []

    # Process paragraphs
    for para in existing_doc.paragraphs:
        if para.text.strip():  # Skip empty paragraphs
            # Determine appropriate style based on content
            text = para.text.strip()

            # Simple heuristics to assign styles
            if len(text) < 100 and (
                    text.isupper() or any(word in text.lower() for word in ['chapter', 'section', 'part'])):
                style_name = 'Heading 1'
            elif len(text) < 80 and text.endswith(':'):
                style_name = 'Heading 2'
            elif text.startswith(('•', '-', '*')) or text[0].isdigit() and text[1:3] in ['. ', ') ']:
                style_name = 'List Paragraph'
            else:
                style_name = 'Normal'

            content_data.append({
                'text': text,
                'style_name': style_name
            })

    # Process tables
    for table_idx, table in enumerate(existing_doc.tables):
        # Add table header
        content_data.append({
            'text': f"Table {table_idx + 1}",
            'style_name': 'Heading 2'
        })

        # Process table content
        for row_idx, row in enumerate(table.rows):
            row_text = []
            for cell in row.cells:
                cell_text = cell.text.strip()
                if cell_text:
                    row_text.append(cell_text)

            if row_text:
                # Join cell contents with tabs for table-like appearance
                combined_text = '\t'.join(row_text)

                # First row might be headers
                if row_idx == 0:
                    content_data.append({
                        'text': combined_text,
                        'font_details': {**default_font, 'bold': True},
                        'paragraph_details': default_para
                    })
                else:
                    content_data.append({
                        'text': combined_text,
                        'font_details': default_font,
                        'paragraph_details': default_para
                    })

    # Create new document with applied formatting
    create_formatted_document_detailed(formatting_info, content_data, output_docx)
    print(f"✅ Existing Word document reformatted: {output_docx}")
    print(f"   Original: {target_docx}")
    print(f"   Formatted: {output_docx}")
    print(f"   Applied formatting from: {source_formatting_json}")


def apply_formatting_to_existing_docx_preserve_structure(source_formatting_json, target_docx, output_docx):
    """
    Apply extracted formatting to an existing Word document while preserving its structure.
    This is more advanced - it tries to preserve tables, lists, and document structure.
    """
    # Load formatting
    formatting_info = load_detailed_formatting_info(source_formatting_json)

    # Read existing document
    existing_doc = Document(target_docx)

    # Create new document with source formatting settings
    new_doc = Document()
    apply_document_settings_detailed(new_doc, formatting_info)

    # Get available styles from source formatting
    available_styles = formatting_info.get('styles_detailed', {})
    paragraph_formats = formatting_info.get('paragraph_formats_detailed', [])

    # Create style mapping
    style_map = {}
    for style_name, style_info in available_styles.items():
        if style_info.get('type') == 'paragraph':
            style_map[style_name] = style_info

    # Get default formatting
    combinations = formatting_info.get('unique_formatting_combinations', {})
    if combinations:
        most_common = max(combinations.items(), key=lambda x: x[1]['count'])
        default_font = most_common[1]['font_details']
        default_para = most_common[1]['paragraph_details']
    else:
        default_font = formatting_info.get('document_defaults', {}).get('default_font', {})
        default_para = formatting_info.get('document_defaults', {}).get('default_paragraph', {})

    # Process each paragraph
    for para in existing_doc.paragraphs:
        if not para.text.strip():
            continue

        # Create new paragraph
        new_para = new_doc.add_paragraph()

        # Determine best style match
        original_style = para.style.name if para.style else 'Normal'
        target_style = original_style if original_style in style_map else 'Normal'

        # Apply style if available
        try:
            new_para.style = target_style
        except:
            pass

        # Apply manual formatting based on extracted data
        if target_style in style_map:
            style_info = style_map[target_style]
            para_format_info = style_info.get('paragraph_format', {})
            font_info = style_info.get('font', {})

            if para_format_info:
                apply_complete_paragraph_formatting(new_para, para_format_info)
        else:
            # Use default formatting
            apply_complete_paragraph_formatting(new_para, default_para)
            font_info = default_font

        # Add text with formatting
        if para.text.strip():
            run = new_para.add_run(para.text)
            if font_info:
                apply_complete_font_formatting(run, font_info)

    # Process tables
    for table in existing_doc.tables:
        # Create new table
        new_table = new_doc.add_table(rows=len(table.rows), cols=len(table.columns))

        # Copy table content with formatting
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                new_cell = new_table.cell(row_idx, col_idx)

                # Clear default paragraph
                new_cell.paragraphs[0].clear()

                # Add cell content with formatting
                if cell.text.strip():
                    cell_para = new_cell.paragraphs[0]
                    run = cell_para.add_run(cell.text)

                    # Apply the book's font formatting to ALL table cells
                    # Use the same font as the book content (Georgia from your book)
                    book_font = default_font.copy()

                    # For first row (headers), make it bold
                    if row_idx == 0:
                        book_font['bold'] = True

                    apply_complete_font_formatting(run, book_font)

                    # Also apply paragraph formatting for consistency
                    apply_complete_paragraph_formatting(cell_para, default_para)

    new_doc.save(output_docx)
    print(f"✅ Document structure preserved and reformatted: {output_docx}")
    print(f"   Original: {target_docx}")
    print(f"   Formatted: {output_docx}")
    print(f"   Applied formatting from: {source_formatting_json}")


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 3:
        print("Usage: python apply_word_formatting_detailed.py <detailed_formatting_json> <action> [additional_args]")
        print("\nActions:")
        print("  showcase     - Create document showing all fonts and formatting")
        print("  clone <text_file> <output.docx> - Apply formatting to plain text file")
        print("  apply-to-docx <input.docx> <output.docx> - Apply formatting to existing Word document")
        print("  apply-preserve <input.docx> <output.docx> - Apply formatting while preserving document structure")
        print("  example      - Create example with sample content")
        print("\nExamples:")
        print("  python apply_word_formatting_detailed.py detailed_formatting.json showcase")
        print(
            "  python apply_word_formatting_detailed.py detailed_formatting.json clone content.txt formatted_content.docx")
        print(
            "  python apply_word_formatting_detailed.py detailed_formatting.json apply-to-docx input.docx output.docx")
        print(
            "  python apply_word_formatting_detailed.py detailed_formatting.json apply-preserve input.docx output.docx")
        sys.exit(1)

    json_path = sys.argv[1]
    action = sys.argv[2]

    try:
        formatting_info = load_detailed_formatting_info(json_path)

        if action == "showcase":
            output_path = json_path.replace('.json', '_showcase.docx')
            create_font_showcase_document(formatting_info, output_path)

        elif action == "clone" and len(sys.argv) >= 5:
            text_file = sys.argv[3]
            output_docx = sys.argv[4]
            clone_document_formatting(json_path, text_file, output_docx)

        elif action == "apply-to-docx" and len(sys.argv) >= 5:
            input_docx = sys.argv[3]
            output_docx = sys.argv[4]
            apply_formatting_to_existing_docx(json_path, input_docx, output_docx)

        elif action == "apply-preserve" and len(sys.argv) >= 5:
            input_docx = sys.argv[3]
            output_docx = sys.argv[4]
            apply_formatting_to_existing_docx_preserve_structure(json_path, input_docx, output_docx)

        elif action == "example":
            # Create example with detailed formatting
            sample_content = [
                {
                    "text": "Chapter Title: Advanced Formatting",
                    "style_name": "Heading 1"
                },
                {
                    "text": "This paragraph demonstrates the detailed formatting extraction and application system.",
                    "style_name": "Normal"
                },
                {
                    "text": "Section Header",
                    "style_name": "Heading 2"
                },
                {
                    "text": "Every font property, spacing, and formatting detail has been captured and applied exactly as it appeared in the original document.",
                    "style_name": "Normal"
                }
            ]

            output_path = json_path.replace('.json', '_detailed_example.docx')
            create_formatted_document_detailed(formatting_info, sample_content, output_path)

        else:
            print("Invalid action or missing arguments.")
            sys.exit(1)

        print(f"\n🎯 SUCCESS! Detailed formatting applied.")

    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)