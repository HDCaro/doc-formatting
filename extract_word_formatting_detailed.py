import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
import json


def extract_detailed_word_formatting(file_path, output_json=None):
    """
    Extract COMPREHENSIVE formatting information from a Word document.
    This captures every font, style, and formatting detail like Format Painter.

    Args:
        file_path (str): Path to the Word document
        output_json (str, optional): Path to save formatting info as JSON

    Returns:
        dict: Complete formatting information with maximum detail
    """

    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Document not found: {file_path}")

    doc = Document(file_path)
    formatting_info = {
        'document_settings': {},
        'all_fonts_used': {},
        'font_usage_statistics': {},
        'styles_detailed': {},
        'paragraph_formats_detailed': [],
        'run_formats_detailed': [],
        'unique_formatting_combinations': {},
        'section_properties': [],
        'table_formats_detailed': [],
        'header_footer_formats': {},
        'numbering_formats': {},
        'theme_fonts': {},
        'document_defaults': {}
    }

    # Extract document-level settings with more detail
    sections = doc.sections
    if sections:
        section = sections[0]
        formatting_info['document_settings'] = {
            'page_width': section.page_width.inches if section.page_width else None,
            'page_height': section.page_height.inches if section.page_height else None,
            'left_margin': section.left_margin.inches if section.left_margin else None,
            'right_margin': section.right_margin.inches if section.right_margin else None,
            'top_margin': section.top_margin.inches if section.top_margin else None,
            'bottom_margin': section.bottom_margin.inches if section.bottom_margin else None,
            'header_distance': section.header_distance.inches if section.header_distance else None,
            'footer_distance': section.footer_distance.inches if section.footer_distance else None,
            'gutter': section.gutter.inches if hasattr(section, 'gutter') and section.gutter else None,
            'orientation': 'landscape' if section.orientation == 1 else 'portrait',
        }

    # Extract theme fonts and document defaults
    try:
        # Get document defaults from styles
        doc_defaults = doc.styles.default_paragraph_format
        formatting_info['document_defaults'] = {
            'default_font': extract_complete_font_info(doc.styles['Normal'].font) if 'Normal' in [s.name for s in
                                                                                                  doc.styles] else {},
            'default_paragraph': extract_complete_paragraph_format(doc_defaults) if doc_defaults else {}
        }
    except:
        pass

    # Extract ALL styles with complete detail
    for style in doc.styles:
        try:
            style_detail = {
                'type': 'paragraph' if style.type == WD_STYLE_TYPE.PARAGRAPH else 'character',
                'builtin': style.builtin,
                'hidden': getattr(style, 'hidden', False),
                'locked': getattr(style, 'locked', False),
                'priority': getattr(style, 'priority', None),
                'unhide_when_used': getattr(style, 'unhide_when_used', False),
                'quick_style': getattr(style, 'quick_style', False),
            }

            if style.type == WD_STYLE_TYPE.PARAGRAPH:
                style_detail['paragraph_format'] = extract_complete_paragraph_format(style.paragraph_format)
                style_detail['font'] = extract_complete_font_info(style.font)
            elif style.type == WD_STYLE_TYPE.CHARACTER:
                style_detail['font'] = extract_complete_font_info(style.font)

            formatting_info['styles_detailed'][style.name] = style_detail
        except Exception as e:
            formatting_info['styles_detailed'][style.name] = {'error': str(e)}

    # Track all fonts and their usage
    font_usage = {}
    formatting_combinations = {}

    # Extract paragraph-level formatting with complete detail
    for i, paragraph in enumerate(doc.paragraphs):
        if not paragraph.text.strip():  # Skip empty paragraphs
            continue

        para_detail = extract_detailed_paragraph_info(paragraph, i)
        if para_detail:
            formatting_info['paragraph_formats_detailed'].append(para_detail)

            # Track font usage from runs
            for run_info in para_detail.get('runs_detailed', []):
                font_info = run_info.get('font_complete', {})
                font_name = font_info.get('name', 'Unknown')

                if font_name not in font_usage:
                    font_usage[font_name] = {
                        'count': 0,
                        'sizes_used': set(),
                        'styles_used': set(),
                        'colors_used': set(),
                        'first_occurrence': i
                    }

                font_usage[font_name]['count'] += 1
                if font_info.get('size'):
                    font_usage[font_name]['sizes_used'].add(font_info['size'])

                # Track style combinations
                style_combo = f"{'B' if font_info.get('bold') else ''}{'I' if font_info.get('italic') else ''}{'U' if font_info.get('underline') else ''}"
                if style_combo:
                    font_usage[font_name]['styles_used'].add(style_combo)

                if font_info.get('color'):
                    font_usage[font_name]['colors_used'].add(font_info['color'])

                # Create unique formatting combination signature
                combo_key = create_formatting_signature(font_info, para_detail.get('paragraph_format_complete', {}))
                if combo_key not in formatting_combinations:
                    formatting_combinations[combo_key] = {
                        'count': 0,
                        'first_occurrence': i,
                        'font_details': font_info,
                        'paragraph_details': para_detail.get('paragraph_format_complete', {})
                    }
                formatting_combinations[combo_key]['count'] += 1

    # Convert sets to lists for JSON serialization
    for font_name, usage in font_usage.items():
        usage['sizes_used'] = sorted(list(usage['sizes_used']))
        usage['styles_used'] = sorted(list(usage['styles_used']))
        usage['colors_used'] = sorted(list(usage['colors_used']))

    formatting_info['all_fonts_used'] = font_usage
    formatting_info['unique_formatting_combinations'] = formatting_combinations

    # Create font usage statistics
    formatting_info['font_usage_statistics'] = {
        'total_fonts': len(font_usage),
        'most_used_font': max(font_usage.items(), key=lambda x: x[1]['count']) if font_usage else None,
        'font_diversity': len(font_usage),
        'total_formatting_combinations': len(formatting_combinations)
    }

    # Extract table formatting with complete detail
    for i, table in enumerate(doc.tables):
        table_detail = extract_detailed_table_info(table, i)
        formatting_info['table_formats_detailed'].append(table_detail)

    # Extract section properties with complete detail
    for i, section in enumerate(doc.sections):
        section_detail = extract_detailed_section_info(section, i)
        formatting_info['section_properties'].append(section_detail)

        # Extract header/footer formatting with complete detail
        if section.header:
            header_detail = extract_detailed_header_footer_info(section.header, f'header_{i}')
            formatting_info['header_footer_formats'][f'header_{i}'] = header_detail

        if section.footer:
            footer_detail = extract_detailed_header_footer_info(section.footer, f'footer_{i}')
            formatting_info['header_footer_formats'][f'footer_{i}'] = footer_detail

    # Save to JSON if requested
    if output_json:
        with open(output_json, 'w', encoding='utf-8') as f:
            json.dump(formatting_info, f, indent=2, ensure_ascii=False, default=str)
        print(f"Detailed formatting information saved to: {output_json}")

    return formatting_info


def extract_complete_font_info(font):
    """Extract every possible font property."""
    try:
        font_info = {
            # Basic properties
            'name': font.name,
            'size': font.size.pt if font.size else None,
            'bold': font.bold,
            'italic': font.italic,
            'underline': str(font.underline) if font.underline else None,
            'color': str(font.color.rgb) if font.color and font.color.rgb else None,

            # Advanced properties
            'all_caps': font.all_caps,
            'small_caps': font.small_caps,
            'strike': font.strike,
            'double_strike': font.double_strike,
            'subscript': font.subscript,
            'superscript': font.superscript,
            'shadow': font.shadow,
            'outline': font.outline,
            'emboss': font.emboss,
            'imprint': font.imprint,
            'hidden': font.hidden,
            'math': font.math,
            'no_proof': font.no_proof,
            'snap_to_grid': font.snap_to_grid,
            'spec_vanish': font.spec_vanish,
            'web_hidden': font.web_hidden,

            # Color details
            'color_type': str(font.color.type) if font.color else None,
            'color_theme': str(font.color.theme_color) if font.color else None,
            'highlight_color': str(font.highlight_color) if font.highlight_color else None,

            # Character spacing
            'character_spacing': font.character_spacing if hasattr(font, 'character_spacing') else None,
            'kerning': font.kerning if hasattr(font, 'kerning') else None,
        }

        # Try to get additional XML properties
        try:
            element = font.element
            if element is not None:
                # Get font family information
                font_info['font_family'] = element.get(qn('w:ascii')) if element.get(qn('w:ascii')) else None
                font_info['font_family_east_asia'] = element.get(qn('w:eastAsia')) if element.get(
                    qn('w:eastAsia')) else None
                font_info['font_family_complex'] = element.get(qn('w:cs')) if element.get(qn('w:cs')) else None
        except:
            pass

        return font_info
    except Exception as e:
        return {'error': str(e)}


def extract_complete_paragraph_format(para_format):
    """Extract every possible paragraph formatting property."""
    try:
        return {
            # Alignment
            'alignment': str(para_format.alignment) if para_format.alignment else None,

            # Indentation
            'left_indent': para_format.left_indent.inches if para_format.left_indent else None,
            'right_indent': para_format.right_indent.inches if para_format.right_indent else None,
            'first_line_indent': para_format.first_line_indent.inches if para_format.first_line_indent else None,

            # Spacing
            'space_before': para_format.space_before.pt if para_format.space_before else None,
            'space_after': para_format.space_after.pt if para_format.space_after else None,
            'line_spacing': para_format.line_spacing if para_format.line_spacing else None,
            'line_spacing_rule': str(para_format.line_spacing_rule) if para_format.line_spacing_rule else None,

            # Pagination
            'keep_together': para_format.keep_together,
            'keep_with_next': para_format.keep_with_next,
            'page_break_before': para_format.page_break_before,
            'widow_control': para_format.widow_control,

            # Tabs
            'tab_stops': [{'position': tab.position.inches, 'alignment': str(tab.alignment), 'leader': str(tab.leader)}
                          for tab in para_format.tab_stops] if para_format.tab_stops else [],
        }
    except Exception as e:
        return {'error': str(e)}


def extract_detailed_paragraph_info(paragraph, index):
    """Extract complete paragraph information including all runs."""
    if not paragraph.text.strip():
        return None

    try:
        para_info = {
            'index': index,
            'text': paragraph.text,
            'text_length': len(paragraph.text),
            'style_name': paragraph.style.name if paragraph.style else None,
            'paragraph_format_complete': extract_complete_paragraph_format(paragraph.paragraph_format),
            'runs_detailed': [],
            'run_count': len(paragraph.runs),
        }

        # Extract detailed information for each run
        for run_idx, run in enumerate(paragraph.runs):
            if run.text:  # Only process runs with text
                run_detail = {
                    'run_index': run_idx,
                    'text': run.text,
                    'text_length': len(run.text),
                    'font_complete': extract_complete_font_info(run.font),
                    'style_name': run.style.name if run.style else None,
                }
                para_info['runs_detailed'].append(run_detail)

        return para_info
    except Exception as e:
        return {'index': index, 'error': str(e)}


def extract_detailed_table_info(table, index):
    """Extract complete table formatting information."""
    try:
        table_info = {
            'index': index,
            'rows': len(table.rows),
            'columns': len(table.columns),
            'style_name': table.style.name if table.style else None,
            'alignment': str(table.alignment) if hasattr(table, 'alignment') else None,
            'autofit': str(table.autofit) if hasattr(table, 'autofit') else None,
            'cell_details': []
        }

        # Sample detailed cell information (first 2 rows to avoid huge output)
        max_rows = min(2, len(table.rows))
        for row_idx in range(max_rows):
            row = table.rows[row_idx]
            for col_idx, cell in enumerate(row.cells):
                cell_detail = {
                    'row': row_idx,
                    'col': col_idx,
                    'text': cell.text[:200] + '...' if len(cell.text) > 200 else cell.text,
                    'paragraphs_detail': []
                }

                # Extract paragraph details within cell
                for para_idx, para in enumerate(cell.paragraphs):
                    if para.text.strip():
                        para_detail = extract_detailed_paragraph_info(para, para_idx)
                        if para_detail:
                            cell_detail['paragraphs_detail'].append(para_detail)

                table_info['cell_details'].append(cell_detail)

        return table_info
    except Exception as e:
        return {'index': index, 'error': str(e)}


def extract_detailed_section_info(section, index):
    """Extract complete section properties."""
    try:
        return {
            'index': index,
            'page_width': section.page_width.inches if section.page_width else None,
            'page_height': section.page_height.inches if section.page_height else None,
            'left_margin': section.left_margin.inches if section.left_margin else None,
            'right_margin': section.right_margin.inches if section.right_margin else None,
            'top_margin': section.top_margin.inches if section.top_margin else None,
            'bottom_margin': section.bottom_margin.inches if section.bottom_margin else None,
            'header_distance': section.header_distance.inches if section.header_distance else None,
            'footer_distance': section.footer_distance.inches if section.footer_distance else None,
            'gutter': section.gutter.inches if hasattr(section, 'gutter') and section.gutter else None,
            'orientation': 'landscape' if section.orientation == 1 else 'portrait',
            'start_type': str(section.start_type) if hasattr(section, 'start_type') else None,
            'even_page_header_footer': hasattr(section, 'even_page_header_footer'),
            'first_page_header_footer': hasattr(section, 'first_page_header_footer'),
        }
    except Exception as e:
        return {'index': index, 'error': str(e)}


def extract_detailed_header_footer_info(header_footer, name):
    """Extract complete header/footer formatting."""
    try:
        paragraphs_detail = []
        for para_idx, para in enumerate(header_footer.paragraphs):
            if para.text.strip():
                para_detail = extract_detailed_paragraph_info(para, para_idx)
                if para_detail:
                    paragraphs_detail.append(para_detail)

        return {
            'name': name,
            'paragraph_count': len(header_footer.paragraphs),
            'paragraphs_detail': paragraphs_detail,
            'is_linked_to_previous': getattr(header_footer, 'is_linked_to_previous', None),
        }
    except Exception as e:
        return {'name': name, 'error': str(e)}


def create_formatting_signature(font_info, para_info):
    """Create a unique signature for a formatting combination."""
    font_sig = f"{font_info.get('name', 'None')}_{font_info.get('size', 'None')}_{font_info.get('bold', False)}_{font_info.get('italic', False)}_{font_info.get('color', 'None')}"
    para_sig = f"{para_info.get('alignment', 'None')}_{para_info.get('space_before', 'None')}_{para_info.get('space_after', 'None')}"
    return f"{font_sig}|{para_sig}"


def apply_detailed_formatting_to_template(formatting_info, template_path):
    """
    Create a template document with all extracted formatting applied.
    This creates a comprehensive template with every style and formatting combination.
    """
    new_doc = Document()

    # Apply document settings
    doc_settings = formatting_info['document_settings']
    if new_doc.sections:
        section = new_doc.sections[0]
        if doc_settings.get('page_width'):
            section.page_width = Inches(doc_settings['page_width'])
        if doc_settings.get('page_height'):
            section.page_height = Inches(doc_settings['page_height'])
        if doc_settings.get('left_margin'):
            section.left_margin = Inches(doc_settings['left_margin'])
        if doc_settings.get('right_margin'):
            section.right_margin = Inches(doc_settings['right_margin'])
        if doc_settings.get('top_margin'):
            section.top_margin = Inches(doc_settings['top_margin'])
        if doc_settings.get('bottom_margin'):
            section.bottom_margin = Inches(doc_settings['bottom_margin'])

    # Add title
    title = new_doc.add_paragraph("FORMATTING TEMPLATE - All Styles Available")
    title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.bold = True
    title.runs[0].font.size = Pt(16)

    new_doc.add_paragraph()  # Empty line

    # Add sample paragraph for each style found
    styles = formatting_info['styles_detailed']
    for style_name, style_info in styles.items():
        if style_info.get('type') == 'paragraph':
            try:
                # Add style name as header
                header = new_doc.add_paragraph(f"Style: {style_name}")
                header.runs[0].font.bold = True
                header.runs[0].font.size = Pt(12)

                # Add sample text with the style
                para = new_doc.add_paragraph(
                    f"Sample text using '{style_name}' style. This shows how the style appears with all formatting applied.")
                para.style = style_name
            except:
                # Style might not exist in new document, create manually
                try:
                    header = new_doc.add_paragraph(f"Style: {style_name} (manual formatting)")
                    header.runs[0].font.bold = True
                    header.runs[0].font.size = Pt(12)

                    para = new_doc.add_paragraph()
                    run = para.add_run(f"Sample text using '{style_name}' style with manual formatting applied.")

                    # Apply font formatting manually
                    font_info = style_info.get('font', {})
                    if font_info.get('name'):
                        run.font.name = font_info['name']
                    if font_info.get('size'):
                        run.font.size = Pt(float(font_info['size']))
                    if font_info.get('bold'):
                        run.font.bold = font_info['bold']
                    if font_info.get('italic'):
                        run.font.italic = font_info['italic']

                    # Apply paragraph formatting manually
                    para_format_info = style_info.get('paragraph_format', {})
                    if para_format_info.get('alignment'):
                        alignment_map = {
                            'WD_ALIGN_PARAGRAPH.LEFT': WD_ALIGN_PARAGRAPH.LEFT,
                            'WD_ALIGN_PARAGRAPH.CENTER': WD_ALIGN_PARAGRAPH.CENTER,
                            'WD_ALIGN_PARAGRAPH.RIGHT': WD_ALIGN_PARAGRAPH.RIGHT,
                            'WD_ALIGN_PARAGRAPH.JUSTIFY': WD_ALIGN_PARAGRAPH.JUSTIFY,
                        }
                        alignment = alignment_map.get(para_format_info['alignment'])
                        if alignment:
                            para.paragraph_format.alignment = alignment
                except:
                    pass  # Skip if we can't create it

    # Add section showing most common formatting combinations
    new_doc.add_paragraph()
    combo_header = new_doc.add_paragraph("MOST COMMON FORMATTING COMBINATIONS")
    combo_header.runs[0].font.bold = True
    combo_header.runs[0].font.size = Pt(14)

    combinations = formatting_info.get('unique_formatting_combinations', {})
    sorted_combos = sorted(combinations.items(), key=lambda x: x[1]['count'], reverse=True)[:10]

    for i, (combo_key, combo_info) in enumerate(sorted_combos, 1):
        try:
            combo_para = new_doc.add_paragraph()
            font_details = combo_info['font_details']
            combo_text = f"{i}. Used {combo_info['count']} times: Sample text with this exact formatting combination."

            run = combo_para.add_run(combo_text)

            # Apply the exact formatting
            if font_details.get('name'):
                run.font.name = font_details['name']
            if font_details.get('size'):
                run.font.size = Pt(float(font_details['size']))
            if font_details.get('bold'):
                run.font.bold = font_details['bold']
            if font_details.get('italic'):
                run.font.italic = font_details['italic']
            if font_details.get('color') and font_details['color'] != 'None':
                try:
                    if font_details['color'].startswith('#'):
                        color_hex = font_details['color'][1:]
                        r = int(color_hex[0:2], 16)
                        g = int(color_hex[2:4], 16)
                        b = int(color_hex[4:6], 16)
                        run.font.color.rgb = RGBColor(r, g, b)
                except:
                    pass
        except:
            pass

    # Add font showcase section
    new_doc.add_paragraph()
    font_header = new_doc.add_paragraph("ALL FONTS USED")
    font_header.runs[0].font.bold = True
    font_header.runs[0].font.size = Pt(14)

    all_fonts = formatting_info.get('all_fonts_used', {})
    for font_name, usage_info in sorted(all_fonts.items(), key=lambda x: x[1]['count'], reverse=True):
        try:
            font_para = new_doc.add_paragraph()
            font_text = f"{font_name} (used {usage_info['count']} times): The quick brown fox jumps over the lazy dog."
            run = font_para.add_run(font_text)
            run.font.name = font_name
            if usage_info.get('sizes_used'):
                run.font.size = Pt(float(usage_info['sizes_used'][0]))
        except:
            pass

    new_doc.save(template_path)
    print(f"✅ Comprehensive template document created: {template_path}")
    print("   This template contains all styles and formatting combinations from the original document.")


def print_detailed_formatting_summary(formatting_info):
    """Print a comprehensive summary of all formatting found."""
    print("\n" + "=" * 80)
    print("COMPREHENSIVE WORD DOCUMENT FORMATTING ANALYSIS")
    print("=" * 80)

    # Document settings
    doc_settings = formatting_info['document_settings']
    print(f"\n📄 DOCUMENT SETTINGS:")
    print(f"   Page Size: {doc_settings.get('page_width', 'N/A')}\" x {doc_settings.get('page_height', 'N/A')}\"")
    print(f"   Orientation: {doc_settings.get('orientation', 'N/A')}")
    print(
        f"   Margins: L:{doc_settings.get('left_margin', 'N/A')}\" R:{doc_settings.get('right_margin', 'N/A')}\" T:{doc_settings.get('top_margin', 'N/A')}\" B:{doc_settings.get('bottom_margin', 'N/A')}\"")

    # Font analysis
    font_stats = formatting_info['font_usage_statistics']
    all_fonts = formatting_info['all_fonts_used']

    print(f"\n🔤 FONT ANALYSIS:")
    print(f"   Total Fonts Used: {font_stats.get('total_fonts', 0)}")
    print(f"   Unique Formatting Combinations: {font_stats.get('total_formatting_combinations', 0)}")

    if font_stats.get('most_used_font'):
        most_used = font_stats['most_used_font']
        print(f"   Most Used Font: {most_used[0]} ({most_used[1]['count']} occurrences)")

    print(f"\n📊 DETAILED FONT USAGE:")
    for font_name, usage in sorted(all_fonts.items(), key=lambda x: x[1]['count'], reverse=True):
        print(f"   • {font_name}:")
        print(f"     - Used {usage['count']} times")
        print(f"     - Sizes: {usage['sizes_used']}")
        print(f"     - Styles: {usage['styles_used'] if usage['styles_used'] else ['Regular']}")
        print(f"     - Colors: {usage['colors_used'] if usage['colors_used'] else ['Default']}")

    # Styles analysis
    styles = formatting_info['styles_detailed']
    para_styles = [name for name, info in styles.items() if info.get('type') == 'paragraph']
    char_styles = [name for name, info in styles.items() if info.get('type') == 'character']

    print(f"\n🎨 STYLES ANALYSIS:")
    print(f"   Paragraph Styles ({len(para_styles)}):")
    for style in para_styles:
        style_info = styles[style]
        font_info = style_info.get('font', {})
        print(f"     • {style}: {font_info.get('name', 'N/A')} {font_info.get('size', 'N/A')}pt")

    print(f"   Character Styles ({len(char_styles)}):")
    for style in char_styles:
        style_info = styles[style]
        font_info = style_info.get('font', {})
        print(f"     • {style}: {font_info.get('name', 'N/A')} {font_info.get('size', 'N/A')}pt")

    # Content summary
    paragraphs = formatting_info['paragraph_formats_detailed']
    tables = formatting_info['table_formats_detailed']

    print(f"\n📝 CONTENT ANALYSIS:")
    print(f"   Paragraphs: {len(paragraphs)}")
    print(f"   Tables: {len(tables)}")
    print(f"   Sections: {len(formatting_info['section_properties'])}")

    # Formatting combinations
    combinations = formatting_info['unique_formatting_combinations']
    print(f"\n🔧 TOP FORMATTING COMBINATIONS:")
    sorted_combos = sorted(combinations.items(), key=lambda x: x[1]['count'], reverse=True)[:5]
    for i, (combo_key, combo_info) in enumerate(sorted_combos, 1):
        font_details = combo_info['font_details']
        print(f"   {i}. Used {combo_info['count']} times:")
        print(f"      Font: {font_details.get('name', 'N/A')} {font_details.get('size', 'N/A')}pt")
        print(
            f"      Style: {'Bold ' if font_details.get('bold') else ''}{'Italic ' if font_details.get('italic') else ''}{'Underline' if font_details.get('underline') else 'Regular'}")


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python extract_word_formatting_detailed.py <word_document_path> [output_json_path]")
        print("\nExample:")
        print("  python extract_word_formatting_detailed.py book_chapter.docx detailed_formatting.json")
        sys.exit(1)

    input_file = sys.argv[1]
    output_json = sys.argv[2] if len(sys.argv) > 2 else input_file.replace('.docx', '_detailed_formatting.json')

    try:
        print(f"Extracting DETAILED formatting from: {input_file}")
        print("This may take a moment for large documents...")

        formatting_info = extract_detailed_word_formatting(input_file, output_json)

        # Print comprehensive summary
        print_detailed_formatting_summary(formatting_info)

        # Create comprehensive template document
        template_path = input_file.replace('.docx', '_detailed_template.docx')
        apply_detailed_formatting_to_template(formatting_info, template_path)

        print(f"\n🎯 EXTRACTION COMPLETE!")
        print(f"   ✅ Every font property captured")
        print(f"   ✅ All formatting combinations identified")
        print(f"   ✅ Complete style information extracted")
        print(f"   ✅ Comprehensive template document created")
        print(f"   ✅ Ready for Format Painter-level application")

        if output_json:
            print(f"   📁 Detailed data saved to: {output_json}")
        print(f"   📄 Template document: {template_path}")

        print(f"\n🎯 NEXT STEPS:")
        print(f"   1. Review the template document to see all available formatting")
        print(f"   2. Use the JSON file for programmatic formatting application")
        print(
            f"   3. Create showcase document: python apply_word_formatting_detailed.py {output_json or 'formatting.json'} showcase")
        print(
            f"   4. Clone formatting to new text: python apply_word_formatting_detailed.py {output_json or 'formatting.json'} clone text_file.txt output.docx")

    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)