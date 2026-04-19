
# Word Document Formatting Extraction & Application Guide

This comprehensive guide shows you how to extract **every single formatting detail** from a Word document and apply it to new content with Format Painter-level precision, maintaining perfect consistency across your book or document series.

## Files Created

1. **`extract_word_formatting_detailed.py`** - Extracts ALL formatting information with maximum detail
2. **`apply_word_formatting_detailed.py`** - Applies extracted formatting with surgical precision
3. **`word_formatting_guide.md`** - This comprehensive usage guide

## Quick Start

### Step 1: Extract Complete Formatting from Your Book

```bash
# Extract EVERY formatting detail from your book's body text
python extract_word_formatting_detailed.py your_book_chapter.docx book_formatting.json
```

This creates:
- `book_formatting.json` - Complete formatting database with every detail
- `your_book_chapter_detailed_template.docx` - Comprehensive template showing all styles and combinations

### Step 2: Create Font & Formatting Showcase

```bash
# Create a showcase showing every font and formatting combination
python apply_word_formatting_detailed.py book_formatting.json showcase
```

This creates `book_formatting_showcase.docx` displaying every font, size, style, and color used.

### Step 3: Apply Formatting to New Content

```bash
# Clone exact formatting to plain text file
python apply_word_formatting_detailed.py book_formatting.json clone new_chapter.txt formatted_chapter.docx
```

## What Gets Extracted (Format Painter Level Detail)

### Complete Font Information
- **Basic Properties**: Name, size, bold, italic, underline, color
- **Advanced Effects**: Shadow, outline, emboss, imprint, small caps, all caps
- **Character Spacing**: Kerning, character spacing, font families
- **Color Details**: RGB values, theme colors, highlight colors
- **Special Properties**: Subscript, superscript, strike, double strike, hidden text

### Complete Paragraph Formatting
- **Alignment**: Left, center, right, justify, distribute
- **Indentation**: Left, right, first line, hanging indents
- **Spacing**: Before, after, line spacing, line spacing rules
- **Pagination**: Keep together, keep with next, page breaks, widow control
- **Tab Stops**: Position, alignment, leader characters

### Document-Level Settings
- **Page Setup**: Size, orientation, margins, gutter
- **Headers/Footers**: Distance, content, formatting
- **Section Properties**: Multiple sections, different headers/footers
- **Theme Information**: Document defaults, theme fonts

### Advanced Analysis
- **Font Usage Statistics**: Which fonts are used where and how often
- **Formatting Combinations**: Every unique formatting pattern identified
- **Style Analysis**: Complete breakdown of all paragraph and character styles
- **Usage Patterns**: Most common formatting combinations with occurrence counts

## Detailed Output Analysis

When you run the extraction, you'll see comprehensive analysis like:

```
COMPREHENSIVE WORD DOCUMENT FORMATTING ANALYSIS
===============================================

📄 DOCUMENT SETTINGS:
   Page Size: 8.5" x 11.0"
   Orientation: portrait
   Margins: L:1.0" R:1.0" T:1.0" B:1.0"

🔤 FONT ANALYSIS:
   Total Fonts Used: 4
   Unique Formatting Combinations: 23
   Most Used Font: Times New Roman (156 occurrences)

📊 DETAILED FONT USAGE:
   • Times New Roman:
     - Used 156 times
     - Sizes: [11.0, 12.0, 14.0, 18.0]
     - Styles: ['Regular', 'B', 'I', 'BI']
     - Colors: ['#000000', '#1F4E79']
   
   • Calibri:
     - Used 23 times
     - Sizes: [11.0, 16.0]
     - Styles: ['B']
     - Colors: ['#000000']

🎨 STYLES ANALYSIS:
   Paragraph Styles (12):
     • Normal: Times New Roman 12.0pt
     • Heading 1: Calibri 16.0pt
     • Heading 2: Calibri 13.0pt
     • Body Text: Times New Roman 11.0pt

🔧 TOP FORMATTING COMBINATIONS:
   1. Used 89 times:
      Font: Times New Roman 12.0pt
      Style: Regular
   2. Used 34 times:
      Font: Times New Roman 12.0pt
      Style: Bold
   3. Used 23 times:
      Font: Calibri 16.0pt
      Style: Bold
```

## Advanced Usage

### Extract Formatting Only (Programmatic Use)

```python
from extract_word_formatting_detailed import extract_detailed_word_formatting

# Extract without creating template
formatting_info = extract_detailed_word_formatting('book.docx', 'formatting.json')

# Access specific information
fonts_used = formatting_info['all_fonts_used']
most_common_combo = formatting_info['unique_formatting_combinations']
document_settings = formatting_info['document_settings']
```

### Apply Formatting to Custom Content

```python
from apply_word_formatting_detailed import create_formatted_document_detailed, load_detailed_formatting_info

# Load your extracted formatting
formatting_info = load_detailed_formatting_info('book_formatting.json')

# Define your new content with specific formatting
new_content = [
    {
        "text": "Chapter 5: Advanced Topics", 
        "style_name": "Heading 1"
    },
    {
        "text": "This chapter covers advanced concepts with perfect formatting...", 
        "style_name": "Normal"
    },
    {
        "text": "Section 5.1: Implementation Details", 
        "style_name": "Heading 2"
    },
    {
        "text": "Here we discuss implementation with exact font properties...", 
        "font_details": {
            "name": "Times New Roman",
            "size": 12.0,
            "bold": False,
            "italic": True,
            "color": "#1F4E79"
        },
        "paragraph_details": {
            "alignment": "WD_ALIGN_PARAGRAPH.JUSTIFY",
            "space_after": 6.0,
            "line_spacing": 1.15
        }
    }
]

# Create new document with exact formatting
create_formatted_document_detailed(formatting_info, new_content, 'chapter5.docx')
```

### Check Available Formatting Combinations

```python
from apply_word_formatting_detailed import load_detailed_formatting_info

formatting_info = load_detailed_formatting_info('book_formatting.json')

# Get all unique formatting combinations
combinations = formatting_info['unique_formatting_combinations']

print("Available formatting combinations:")
for combo_key, combo_info in combinations.items():
    font_details = combo_info['font_details']
    count = combo_info['count']
    print(f"Used {count} times: {font_details['name']} {font_details['size']}pt")
    if font_details.get('bold'): print("  - Bold")
    if font_details.get('italic'): print("  - Italic")
    if font_details.get('color'): print(f"  - Color: {font_details['color']}")
```

## Practical Workflow for Book Writing

### 1. Set Up Your Master Format

```bash
# Extract complete formatting from your best chapter
python extract_word_formatting_detailed.py chapter1.docx master_format.json
```

**Output:**
- `master_format.json` - Complete formatting database
- `chapter1_detailed_template.docx` - Visual reference with all styles

### 2. Create Comprehensive References

```bash
# Create font showcase document
python apply_word_formatting_detailed.py master_format.json showcase
```

**Output:**
- `master_format_showcase.docx` - Every font, size, style, and color displayed

### 3. Write New Chapters with Perfect Formatting

#### Method 1: Clone Formatting to Plain Text

```bash
# Write in plain text, then apply perfect formatting
echo "Chapter 3: Data Analysis
Introduction
This chapter explores data analysis techniques...
Statistical Methods
We begin with basic statistical concepts..." > chapter3.txt

python apply_word_formatting_detailed.py master_format.json clone chapter3.txt chapter3.docx
```

#### Method 2: Programmatic Content Creation

```python
# chapter_writer.py
from apply_word_formatting_detailed import create_formatted_document_detailed, load_detailed_formatting_info

def write_formatted_chapter(chapter_num, content_outline, formatting_json):
    formatting_info = load_detailed_formatting_info(formatting_json)
    
    # Convert outline to formatted content
    formatted_content = []
    for item in content_outline:
        formatted_content.append({
            "text": item["text"],
            "style_name": item.get("style", "Normal")
        })
    
    # Create the chapter with exact formatting
    output_file = f'chapter_{chapter_num}.docx'
    create_formatted_document_detailed(formatting_info, formatted_content, output_file)
    print(f"Chapter {chapter_num} created with perfect formatting: {output_file}")

# Example usage
chapter_3_outline = [
    {"text": "Chapter 3: Data Analysis", "style": "Heading 1"},
    {"text": "Introduction", "style": "Heading 2"},
    {"text": "This chapter explores data analysis techniques with perfect formatting consistency.", "style": "Normal"},
    {"text": "Statistical Methods", "style": "Heading 2"},
    {"text": "We begin with basic statistical concepts, maintaining exact font properties.", "style": "Normal"},
]

write_formatted_chapter(3, chapter_3_outline, 'master_format.json')
```

### 4. Batch Process Multiple Chapters

```python
# batch_formatter.py
import os
from apply_word_formatting_detailed import create_formatted_document_detailed, load_detailed_formatting_info

def format_all_chapters(chapters_data, formatting_json):
    formatting_info = load_detailed_formatting_info(formatting_json)
    
    for chapter_num, content in chapters_data.items():
        output_file = f'formatted_chapter_{chapter_num}.docx'
        create_formatted_document_detailed(formatting_info, content, output_file)
        print(f"✅ Formatted with exact properties: {output_file}")

# Your chapter data with specific formatting requirements
chapters = {
    4: [
        {"text": "Chapter 4: Results", "style_name": "Heading 1"},
        {"text": "Our analysis revealed several key findings with perfect formatting...", "style_name": "Normal"},
    ],
    5: [
        {"text": "Chapter 5: Conclusions", "style_name": "Heading 1"},
        {"text": "In conclusion, this study demonstrates consistent formatting...", "style_name": "Normal"},
    ]
}

format_all_chapters(chapters, 'master_format.json')
```

## Format Painter Level Features

### Complete Font Property Cloning

The detailed extraction captures **every font property**:

```python
# Example of complete font information extracted
font_details = {
    "name": "Times New Roman",
    "size": 12.0,
    "bold": False,
    "italic": True,
    "underline": "WD_UNDERLINE.SINGLE",
    "color": "#1F4E79",
    "all_caps": False,
    "small_caps": False,
    "strike": False,
    "double_strike": False,
    "subscript": False,
    "superscript": False,
    "shadow": False,
    "outline": False,
    "emboss": False,
    "imprint": False,
    "hidden": False,
    "highlight_color": "YELLOW",
    "character_spacing": 0.0,
    "kerning": 0.0,
    "font_family": "Times New Roman",
    "color_type": "RGB",
    "color_theme": None
}
```

### Advanced Formatting Analysis

```python
# Access detailed formatting statistics
formatting_info = load_detailed_formatting_info('book_format.json')

# Font usage analysis
font_stats = formatting_info['font_usage_statistics']
print(f"Total fonts used: {font_stats['total_fonts']}")
print(f"Most used font: {font_stats['most_used_font']}")

# Formatting combination analysis
combinations = formatting_info['unique_formatting_combinations']
print(f"Unique formatting patterns: {len(combinations)}")

# Document settings
doc_settings = formatting_info['document_settings']
print(f"Page size: {doc_settings['page_width']}\" x {doc_settings['page_height']}\"")
print(f"Margins: {doc_settings['left_margin']}\", {doc_settings['right_margin']}\", {doc_settings['top_margin']}\", {doc_settings['bottom_margin']}\"")
```

## Troubleshooting

### Common Issues

1. **Font Not Available**: If a font isn't installed, Word will substitute with a similar font. The script captures the original font name for reference.

2. **Complex Formatting**: Very complex formatting with custom XML elements might need manual adjustment.

3. **Large Documents**: Processing very large documents may take time. The script shows progress indicators.

### Validation and Quality Control

```python
# validate_detailed_formatting.py
from extract_word_formatting_detailed import extract_detailed_word_formatting, print_detailed_formatting_summary

# Compare original and new document formatting
original_format = extract_detailed_word_formatting('original.docx')
new_format = extract_detailed_word_formatting('new_chapter.docx')

print("ORIGINAL DOCUMENT ANALYSIS:")
print_detailed_formatting_summary(original_format)

print("\nNEW DOCUMENT ANALYSIS:")
print_detailed_formatting_summary(new_format)

# Compare font usage
orig_fonts = set(original_format['all_fonts_used'].keys())
new_fonts = set(new_format['all_fonts_used'].keys())

print(f"\nFONT CONSISTENCY CHECK:")
print(f"Fonts in original: {orig_fonts}")
print(f"Fonts in new: {new_fonts}")
print(f"Missing fonts: {orig_fonts - new_fonts}")
print(f"Extra fonts: {new_fonts - orig_fonts}")
```

## Best Practices

1. **Use a Master Template**: Extract formatting from your best-formatted chapter as the master reference
2. **Consistent Style Names**: Always use the same style names across chapters
3. **Test First**: Create a small test document before processing large amounts of content
4. **Backup Originals**: Always keep backups of your original documents
5. **Version Control**: Track changes to your formatting JSON files
6. **Regular Validation**: Periodically check that new documents match the original formatting

## Integration with Your Workflow

### With Markdown

```python
# markdown_to_formatted_word.py
import markdown
from bs4 import BeautifulSoup
from apply_word_formatting_detailed import create_formatted_document_detailed, load_detailed_formatting_info

def markdown_to_formatted_word(md_file, formatting_json, output_docx):
    # Read markdown
    with open(md_file, 'r', encoding='utf-8') as f:
        md_content = f.read()
    
    # Convert to HTML
    html = markdown.markdown(md_content)
    soup = BeautifulSoup(html, 'html.parser')
    
    # Convert to Word content format with exact formatting
    content = []
    for element in soup.find_all(['h1', 'h2', 'h3', 'p']):
        style_map = {
            'h1': 'Heading 1',
            'h2': 'Heading 2', 
            'h3': 'Heading 3',
            'p': 'Normal'
        }
        
        content.append({
            "text": element.get_text(),
            "style_name": style_map.get(element.name, 'Normal')
        })
    
    # Create formatted document with exact properties
    formatting_info = load_detailed_formatting_info(formatting_json)
    create_formatted_document_detailed(formatting_info, content, output_docx)

# Usage
markdown_to_formatted_word('chapter6.md', 'master_format.json', 'chapter6.docx')
```

### With Content Management Systems

```python
# cms_to_word.py
from apply_word_formatting_detailed import create_formatted_document_detailed, load_detailed_formatting_info

def cms_content_to_word(cms_data, formatting_json, output_docx):
    """Convert CMS content to Word with exact formatting."""
    formatting_info = load_detailed_formatting_info(formatting_json)
    
    content = []
    for item in cms_data:
        # Map CMS content types to Word styles
        style_mapping = {
            'title': 'Heading 1',
            'subtitle': 'Heading 2',
            'body': 'Normal',
            'quote': 'Quote',
            'caption': 'Caption'
        }
        
        content.append({
            "text": item['text'],
            "style_name": style_mapping.get(item['type'], 'Normal')
        })
    
    create_formatted_document_detailed(formatting_info, content, output_docx)

# Example CMS data
cms_data = [
    {"type": "title", "text": "Chapter 7: Advanced Integration"},
    {"type": "body", "text": "This chapter demonstrates CMS integration..."},
    {"type": "subtitle", "text": "API Configuration"},
    {"type": "body", "text": "Configure your API endpoints as follows..."}
]

cms_content_to_word(cms_data, 'master_format.json', 'chapter7.docx')
```

## Comparison: Basic vs Detailed Extraction

| Feature | Basic Version | **Detailed Version** |
|---------|---------------|---------------------|
| Font Properties | 5 basic properties | **25+ complete properties** |
| Usage Analysis | None | **Complete statistics & patterns** |
| Formatting Combinations | None | **Every unique combination tracked** |
| Color Support | Basic RGB | **Complete RGB + theme + highlight** |
| Character Effects | Bold, italic only | **Shadow, outline, emboss, all caps, etc.** |
| Template Quality | Basic style samples | **Complete showcase with examples** |
| Application Precision | Style-based approximation | **Property-by-property exact cloning** |
| Font Usage Tracking | None | **Detailed usage statistics** |
| Paragraph Analysis | Basic spacing | **Complete pagination & tab stops** |
| Document Settings | Basic margins | **Complete page setup & sections** |

## Performance Considerations

- **Large Documents**: Processing time scales with document size and complexity
- **Memory Usage**: Detailed analysis requires more memory for comprehensive data
- **JSON File Size**: Detailed formatting files are larger but contain complete information
- **Template Generation**: Creating comprehensive templates takes additional time but provides complete reference

This enhanced system provides **true Format Painter functionality** at the document level - capturing and applying every single formatting detail exactly as it appears in your original document. Perfect for maintaining absolute consistency across book chapters, document series, or any professional writing project requiring precise formatting control.
