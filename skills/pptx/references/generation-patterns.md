# PPTX Generation Patterns

Reference for advanced generation scenarios: multi-layout decks, tables, charts, and theme customization.

## Multi-Layout Deck Generation

When a deck uses multiple layout types, maintain a layout registry keyed by name:

```python
from pptx import Presentation
from pptx.util import Inches, Pt

def build_layout_registry(prs: Presentation) -> dict[str, any]:
    return {layout.name: layout for layout in prs.slide_layouts}

def add_title_slide(prs, registry, title: str, subtitle: str):
    slide = prs.slides.add_slide(registry["Title Slide"])
    slide.placeholders[0].text = title
    slide.placeholders[1].text = subtitle
    return slide

def add_content_slide(prs, registry, title: str, bullets: list[dict]):
    slide = prs.slides.add_slide(registry["Title and Content"])
    slide.placeholders[0].text = title
    tf = slide.placeholders[1].text_frame
    tf.clear()
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = b["text"]
        p.level = b.get("level", 0)
    return slide

def add_section_header(prs, registry, title: str, subtitle: str = ""):
    slide = prs.slides.add_slide(registry["Section Header"])
    slide.placeholders[0].text = title
    if subtitle and len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle
    return slide
```

## Table Insertion

Tables are not placeholder content — add them as shapes at specific positions:

```python
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

def add_table_slide(prs, registry, title: str, headers: list[str], rows: list[list[str]]):
    slide = prs.slides.add_slide(registry["Title Only"])
    slide.placeholders[0].text = title

    # Position and size
    left, top = Inches(0.5), Inches(1.5)
    width, height = Inches(9), Inches(5)

    n_cols = len(headers)
    n_rows = len(rows) + 1      # +1 for header row
    table = slide.shapes.add_table(n_rows, n_cols, left, top, width, height).table

    # Header row
    for col_idx, header in enumerate(headers):
        cell = table.cell(0, col_idx)
        cell.text = header
        cell.text_frame.paragraphs[0].runs[0].font.bold = True
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0x1F, 0x49, 0x7D)  # dark blue
        cell.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for row_idx, row in enumerate(rows):
        for col_idx, value in enumerate(row):
            table.cell(row_idx + 1, col_idx).text = str(value)

    return slide
```

## Image Insertion

```python
from pptx.util import Inches
from io import BytesIO

def add_image_slide(prs, registry, title: str, image_path: str, caption: str = ""):
    slide = prs.slides.add_slide(registry["Title Only"])
    slide.placeholders[0].text = title

    left, top = Inches(1.5), Inches(1.5)
    width, height = Inches(7), Inches(5)
    slide.shapes.add_picture(image_path, left, top, width, height)

    if caption:
        txBox = slide.shapes.add_textbox(left, top + height, width, Inches(0.4))
        txBox.text_frame.text = caption

    return slide

def add_image_from_bytes(slide, img_bytes: bytes, left, top, width, height):
    """Insert an image from bytes (e.g., downloaded or generated image)."""
    from pptx.util import Inches
    stream = BytesIO(img_bytes)
    slide.shapes.add_picture(stream, left, top, width, height)
```

## Text Formatting

Apply bold, italic, font size, and color at the run level:

```python
from pptx.util import Pt
from pptx.dml.color import RGBColor

def format_paragraph(paragraph, text: str, bold: bool = False,
                     italic: bool = False, size_pt: int = 18,
                     color_rgb: tuple = None):
    paragraph.text = text
    run = paragraph.runs[0]
    run.font.bold = bold
    run.font.italic = italic
    run.font.size = Pt(size_pt)
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)
```

## Slide Reordering and Deletion

python-pptx does not expose a direct slide reorder API. Manipulate the XML:

```python
from pptx.oxml.ns import qn
from lxml import etree
import copy

def move_slide(prs, old_index: int, new_index: int):
    xml_slides = prs.slides._sldIdLst
    slides = list(xml_slides)
    slide_element = slides[old_index]
    xml_slides.remove(slide_element)
    xml_slides.insert(new_index, slide_element)

def delete_slide(prs, index: int):
    xml_slides = prs.slides._sldIdLst
    slides = list(xml_slides)
    rId = slides[index].get("r:id")
    xml_slides.remove(slides[index])
    prs.part.drop_rel(rId)
```

## Batch Generation Pipeline

For recurring report generation (daily, weekly), use a checkpoint pattern:

```python
import json
import hashlib
from pathlib import Path

def generate_deck(data: dict, template_path: str, output_dir: str) -> str:
    """Idempotent: same data → same output file."""
    data_hash = hashlib.md5(json.dumps(data, sort_keys=True).encode()).hexdigest()[:8]
    output_path = Path(output_dir) / f"report_{data_hash}.pptx"

    if output_path.exists():
        return str(output_path)     # already generated, skip

    prs = Presentation(template_path)
    registry = build_layout_registry(prs)

    # Delete template placeholder slides (if any)
    while prs.slides:
        xml_slides = prs.slides._sldIdLst
        rId = list(xml_slides)[0].get("r:id")
        xml_slides.remove(list(xml_slides)[0])
        prs.part.drop_rel(rId)

    add_title_slide(prs, registry, data["title"], data["subtitle"])
    for section in data["sections"]:
        if section.get("is_header"):
            add_section_header(prs, registry, section["title"])
        elif section.get("table"):
            add_table_slide(prs, registry, section["title"],
                            section["headers"], section["rows"])
        else:
            add_content_slide(prs, registry, section["title"],
                              section["bullets"])

    prs.save(str(output_path))
    return str(output_path)
```

## Theme Color Extraction

Extract the theme's accent colors for programmatic use:

```python
from lxml import etree
import zipfile

def get_theme_colors(pptx_path: str) -> dict[str, str]:
    with zipfile.ZipFile(pptx_path) as z:
        theme_files = [n for n in z.namelist() if "theme/theme" in n]
        if not theme_files:
            return {}
        tree = etree.fromstring(z.read(theme_files[0]))

    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    colors = {}
    for elem in tree.findall(".//a:srgbClr", ns):
        parent = elem.getparent()
        if parent is not None:
            tag = parent.tag.split("}")[-1]
            colors[tag] = elem.get("val")
    return colors
```

## Content Validation Before Rendering

```python
def validate_deck(deck: dict) -> list[str]:
    errors = []
    for i, slide in enumerate(deck.get("slides", [])):
        if len(slide.get("title", "")) > 80:
            errors.append(f"Slide {i+1}: title exceeds 80 chars")
        bullets = slide.get("bullets", [])
        if len(bullets) > 6:
            errors.append(f"Slide {i+1}: {len(bullets)} bullets exceeds limit of 6")
        for j, b in enumerate(bullets):
            if len(b.get("text", "")) > 120:
                errors.append(f"Slide {i+1}, bullet {j+1}: text exceeds 120 chars")
            if b.get("level", 0) > 2:
                errors.append(f"Slide {i+1}, bullet {j+1}: nesting depth > 2")
    return errors
```
