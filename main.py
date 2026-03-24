"""
Jupyter Notebook to PowerPoint Converter with AI Enhancement

Converts Jupyter notebook (.ipynb) files into professional PowerPoint presentations.
"""

import argparse
import json
import sys
from pathlib import Path

import nbformat
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn


# Color scheme - Professional blue theme
COLORS = {
    'primary': RGBColor(0, 51, 102),      # Dark blue
    'secondary': RGBColor(0, 102, 153),     # Medium blue
    'accent': RGBColor(0, 153, 204),        # Light blue
    'text': RGBColor(51, 51,51),            # Dark gray
    'light_text': RGBColor(102, 102, 102),  # Medium gray
    'code_bg': RGBColor(245, 245, 245),     # Light gray
    'code_keyword': RGBColor(0, 51, 160),   # Blue
    'code_string': RGBColor(0, 102, 51),    # Green
    'code_comment': RGBColor(128, 128, 128), # Gray
    'title_bg': RGBColor(0, 51, 102),       # Title background
}


def read_notebook(nb_path: str) -> nbformat.NotebookNode:
    """Read and parse a Jupyter notebook file."""
    with open(nb_path, 'r', encoding='utf-8') as f:
        return nbformat.read(f, as_version=4)


def call_ollama(prompt: str, model: str = "qwen3.5:cloud") -> str:
    """Call Ollama API to get LLM response."""
    import requests

    try:
        response = requests.post(
            "http://localhost:11434/api/generate",
            json={"model": model, "prompt": prompt, "stream": False},
            timeout=30
        )
        if response.status_code == 200:
            return response.json().get("response", "")
        return ""
    except Exception as e:
        print(f"Warning: Ollama not available: {e}")
        return ""


def enhance_content_with_ai(cells_content: str, model: str = "qwen3.5:cloud") -> dict:
    """Use Ollama to enhance notebook content."""
    prompt = f"""Analyze this Jupyter notebook content and provide:
1. A short descriptive title (max 5 words)
2. A brief summary (max 2 sentences)
3. Key topics (3-5 keywords)

Notebook content:
{cells_content[:2000]}

Respond in JSON format:
{{"title": "...", "summary": "...", "topics": ["...", "..."]}}"""

    result = call_ollama(prompt, model)
    try:
        # Extract JSON from response
        if "{" in result and "}" in result:
            json_str = result[result.find("{"):result.rfind("}")+1]
            return json.loads(json_str)
    except:
        pass
    return {}


def extract_cell_content(cell: nbformat.NotebookNode) -> tuple[str, str]:
    """Extract content from a notebook cell."""
    if cell.cell_type == 'markdown':
        return ('markdown', cell.source or '')
    elif cell.cell_type == 'code':
        return ('code', cell.source or '')
    elif cell.cell_type == 'raw':
        return ('raw', cell.source or '')
    return ('', '')


def set_slide_background(slide):
    """Set gradient background for slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(250, 250, 252)


def add_header_bar(slide, width=Inches(13.333), height=Inches(0.8)):
    """Add colored header bar to slide."""
    left = Inches(0)
    top = Inches(0)
    shape = slide.shapes.add_shape(1, left, top, width, height)  # Rectangle
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLORS['primary']
    shape.line.fill.background()


def create_presentation(title: str = "Presentation") -> Presentation:
    """Create a new PowerPoint presentation with styled title slide."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Title slide with gradient effect
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)

    # Add colored header
    header = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    header.fill.solid()
    header.fill.fore_color.rgb = COLORS['primary']
    header.line.fill.background()

    # Title
    title_text = slide.shapes.title
    title_text.text = title
    title_text.top = Inches(2)
    title_text.height = Inches(1.5)

    # Style title
    for paragraph in title_text.text_frame.paragraphs:
        paragraph.font.size = Pt(44)
        paragraph.font.bold = True
        paragraph.font.color.rgb = RGBColor(255, 255, 255)
        paragraph.alignment = PP_ALIGN.CENTER

    # Subtitle
    subtitle = slide.placeholders[1]
    subtitle.text = "Converted from Jupyter Notebook"
    subtitle.top = Inches(4)
    subtitle.height = Inches(1)

    for paragraph in subtitle.text_frame.paragraphs:
        paragraph.font.size = Pt(24)
        paragraph.font.color.rgb = COLORS['light_text']
        paragraph.alignment = PP_ALIGN.CENTER

    return prs


def add_markdown_slide(prs: Presentation, content: str, title: str = None):
    """Add a styled slide with markdown content."""
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # Add header bar
    add_header_bar(slide)

    # Title
    if title:
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(12), Inches(0.6))
        tf = title_box.text_frame
        tf.text = title
        for p in tf.paragraphs:
            p.font.size = Pt(24)
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 255, 255)

    # Content box with border
    left = Inches(0.5)
    top = Inches(1.1)
    width = Inches(12.333)
    height = Inches(6)

    content_box = slide.shapes.add_textbox(left, top, width, height)
    tf = content_box.text_frame
    tf.word_wrap = True

    # Style content
    paragraphs = content.strip().split('\n\n')
    for i, para in enumerate(paragraphs):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        p.text = para.strip()
        p.font.size = Pt(18)
        p.font.color.rgb = COLORS['text']
        p.space_after = Pt(14)
        p.level = 0

    return slide


def add_code_slide(prs: Presentation, code: str, title: str = None):
    """Add a styled slide with code."""
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # Add header bar
    add_header_bar(slide)

    # Code label
    label_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(3), Inches(0.5))
    tf = label_box.text_frame
    tf.text = "Code Snippet"
    for p in tf.paragraphs:
        p.font.size = Pt(14)
        p.font.color.rgb = RGBColor(255, 255, 255)

    # Code title if provided
    if title:
        title_box = slide.shapes.add_textbox(Inches(4), Inches(0.15), Inches(8), Inches(0.5))
        tf = title_box.text_frame
        tf.text = title
        for p in tf.paragraphs:
            p.font.size = Pt(14)
            p.font.color.rgb = RGBColor(200, 200, 200)

    # Code box with styling
    left = Inches(0.5)
    top = Inches(1.1)
    width = Inches(12.333)
    height = Inches(6)

    # Background shape
    bg = slide.shapes.add_shape(1, left, top, width, height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLORS['code_bg']
    bg.line.color.rgb = COLORS['primary']
    bg.line.width = Pt(1)

    code_box = slide.shapes.add_textbox(left + Inches(0.3), top + Inches(0.3),
                                         width - Inches(0.6), height - Inches(0.6))
    tf = code_box.text_frame
    tf.word_wrap = True

    # Apply syntax highlighting colors
    lines = code.split('\n')
    keywords = ['def', 'class', 'import', 'from', 'return', 'if', 'else', 'elif',
                 'for', 'while', 'in', 'try', 'except', 'with', 'as', 'True', 'False', 'None']

    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        # Simple syntax highlighting
        p.font.size = Pt(15)
        p.font.name = 'Consolas'
        p.font.color.rgb = COLORS['text']
        p.space_after = Pt(4)

        # Highlight keywords
        for kw in keywords:
            if kw in line:
                p.font.color.rgb = COLORS['code_keyword']
                break

    tf.text = code
    return slide


def add_summary_slide(prs: Presentation, title: str, summary: dict):
    """Add an AI-generated summary slide."""
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # Header
    add_header_bar(slide)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(12), Inches(0.6))
    tf = title_box.text_frame
    tf.text = "Summary"
    for p in tf.paragraphs:
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)

    # Summary content
    content_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.3), Inches(12), Inches(5))
    tf = content_box.text_frame

    # Title
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = COLORS['primary']
    p.space_after = Pt(20)

    # Summary text
    if summary.get('summary'):
        p = tf.add_paragraph()
        p.text = summary['summary']
        p.font.size = Pt(20)
        p.font.color.rgb = COLORS['text']
        p.space_after = Pt(20)

    # Topics
    if summary.get('topics'):
        p = tf.add_paragraph()
        p.text = "Key Topics:"
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = COLORS['secondary']
        p.space_after = Pt(10)

        for topic in summary['topics']:
            p = tf.add_paragraph()
            p.text = f"• {topic}"
            p.font.size = Pt(18)
            p.font.color.rgb = COLORS['text']
            p.level = 1

    return slide


def convert_notebook_to_ppt(nb_path: str, output_path: str = None, use_ai: bool = True):
    """
    Convert a Jupyter notebook to a PowerPoint presentation with AI enhancement.
    """
    nb_path = Path(nb_path)

    if not nb_path.exists():
        raise FileNotFoundError(f"Notebook not found: {nb_path}")

    if output_path is None:
        output_path = nb_path.with_suffix('.pptx')
    else:
        output_path = Path(output_path)

    print(f"Reading notebook: {nb_path}")
    notebook = read_notebook(nb_path)

    # Get notebook title from metadata or filename
    title = notebook.metadata.get('title', nb_path.stem)

    # Collect all content for AI analysis
    all_content = ""
    for cell in notebook.cells:
        _, content = extract_cell_content(cell)
        all_content += content + "\n"

    # AI enhancement
    summary = {}
    if use_ai:
        print("Analyzing content with AI...")
        summary = enhance_content_with_ai(all_content)
        if summary:
            print(f"AI generated: {summary.get('title', 'N/A')}")

    # Create presentation
    print("Creating presentation...")
    prs = create_presentation(title)

    # Process cells
    slide_count = 1

    for i, cell in enumerate(notebook.cells):
        cell_type, content = extract_cell_content(cell)

        if not content.strip():
            continue

        if cell_type == 'markdown':
            lines = content.strip().split('\n')
            slide_title = None
            body = content

            if lines and lines[0].startswith('#'):
                slide_title = lines[0].lstrip('#').strip()
                body = '\n'.join(lines[1:]).strip()

            print(f"Adding slide {slide_count}: {slide_title or 'Content'}")
            add_markdown_slide(prs, body, slide_title)
            slide_count += 1

        elif cell_type == 'code':
            print(f"Adding code slide {slide_count}")
            add_code_slide(prs, content)
            slide_count += 1

    # Add summary slide if AI was used
    if use_ai and summary:
        print(f"Adding AI summary slide")
        add_summary_slide(prs, title, summary)
        slide_count += 1

    # Save presentation
    print(f"Saving to: {output_path}")
    prs.save(str(output_path))
    print(f"Successfully created: {output_path}")
    print(f"Total slides: {slide_count}")

    return output_path


def main():
    """Main entry point for the converter."""
    parser = argparse.ArgumentParser(
        description='Convert Jupyter notebooks to PowerPoint presentations with AI enhancement'
    )
    parser.add_argument('input', help='Path to the input .ipynb file')
    parser.add_argument('-o', '--output', help='Path for the output .pptx file')
    parser.add_argument('--no-ai', action='store_true', help='Disable AI enhancement')
    parser.add_argument('-m', '--model', default='qwen3.5:cloud', help='Ollama model to use')
    parser.add_argument('-v', '--verbose', action='store_true', help='Enable verbose output')

    args = parser.parse_args()

    try:
        use_ai = not args.no_ai
        output_path = convert_notebook_to_ppt(
            args.input,
            args.output,
            use_ai=use_ai
        )
        print(f"\nConversion complete! Output: {output_path}")
    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"Error during conversion: {e}", file=sys.stderr)
        if args.verbose:
            raise
        sys.exit(1)


if __name__ == "__main__":
    main()