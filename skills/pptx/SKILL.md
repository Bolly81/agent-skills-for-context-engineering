---
name: pptx
description: This skill should be used when the user asks to "create a PowerPoint", "generate slides", "build a presentation", "parse PPTX files", "extract text from PowerPoint", or mentions python-pptx, pptxgenjs, slide generation, presentation automation, or converting presentations to other formats.
---

# PPTX Presentation Engineering

Build, parse, and transform PowerPoint presentations programmatically. A PPTX file is a ZIP archive of XML documents — understanding this structure enables reliable generation and extraction without fighting opaque library abstractions.

Agent-generated presentations follow a staged pipeline: structure content first, then render. Mixing content decisions with rendering calls produces brittle code and incoherent slides.

## When to Activate

Activate this skill when:
- Generating presentations from structured data, documents, or LLM output
- Extracting text, tables, or metadata from existing PPTX files for downstream use
- Automating slide creation for reports, summaries, or recurring briefings
- Building agents that produce presentation artifacts as deliverables
- Converting between PPTX and other formats (PDF, images, markdown)
- Designing template-based slide generation pipelines
- Parsing PPTX files to feed content into an agent's context

## Core Concepts

### The Staged Pipeline

Always separate content structuring from rendering. Generate a structured representation of the full presentation first (JSON or dataclass), then render it in a single pass. This separation makes content auditable before rendering and lets agents revise structure without touching rendering logic.

```
acquire → structure → validate → render → export
```

Each stage is idempotent and can be checkpointed to disk, which supports debugging and incremental regeneration.

### PPTX Internals

A `.pptx` file is a ZIP archive. Its key contents:
- `ppt/slides/slide{N}.xml` — slide content
- `ppt/slideLayouts/` — named layout templates
- `ppt/slideMasters/` — master theme/fonts
- `ppt/media/` — embedded images
- `ppt/charts/` — editable chart data (separate from flat images)

Understanding this matters for extraction: renaming `.pptx` to `.zip` and unzipping gives raw XML, which is useful for debugging and for writing custom parsers when libraries fall short.

### Content Hierarchy

PPTX has three layout levels that agents frequently confuse:
1. **Slide Master** — global fonts, colors, background. Changing this affects all slides.
2. **Slide Layout** — named template (`Title Slide`, `Title and Content`, `Blank`). Inherits from master.
3. **Slide** — individual slide. Inherits from its layout.

Shapes on a slide inherit formatting from their placeholder in the layout, which inherits from the master. Overriding at the wrong level produces inconsistent results.

## Detailed Topics

### Library Selection

**Python — python-pptx** (most common)
```python
pip install python-pptx
```
Best for template-based generation and fine-grained XML control. API surface is large but consistent.

**JavaScript — PptxGenJS**
```javascript
npm install pptxgenjs
```
Better for browser-side or Node.js generation pipelines. Output is compatible with PowerPoint and LibreOffice.

**Extraction-only — unzip + lxml**
For pure content extraction (RAG, summarization), bypass the library entirely: unzip the PPTX and parse XML with `lxml`. Faster and dependency-light.

### Template-First Generation

Always start from an existing PPTX template rather than building from scratch. Templates carry brand fonts, colors, and approved layouts. Creating from scratch produces visually inconsistent slides and loses theme inheritance.

```python
from pptx import Presentation

prs = Presentation("template.pptx")        # load, never create from scratch
layout = prs.slide_layouts[1]              # "Title and Content"
slide = prs.slides.add_slide(layout)

title = slide.placeholders[0]
body = slide.placeholders[1]

title.text = "Quarterly Results"
body.text_frame.text = "Revenue up 12%"
body.text_frame.paragraphs[0].level = 0
```

Enumerate available layouts before writing generation code:
```python
for i, layout in enumerate(prs.slide_layouts):
    print(i, layout.name)
```

### Structured Content Model

Represent a presentation as a dataclass or dict before rendering:

```python
from dataclasses import dataclass, field

@dataclass
class Bullet:
    text: str
    level: int = 0          # 0 = top-level, 1 = sub-bullet

@dataclass
class Slide:
    layout: str             # matches layout.name in template
    title: str
    bullets: list[Bullet] = field(default_factory=list)
    notes: str = ""

@dataclass
class Deck:
    title: str
    slides: list[Slide] = field(default_factory=list)
```

Have the agent produce a `Deck` object in JSON, validate it, then pass it to a pure rendering function. This separates LLM non-determinism from deterministic rendering.

### Content Extraction

Extract text from PPTX for use in agent context (summarization, RAG, indexing):

```python
from pptx import Presentation

def extract_slides(path: str) -> list[dict]:
    prs = Presentation(path)
    slides = []
    for i, slide in enumerate(prs.slides):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    line = para.text.strip()
                    if line:
                        texts.append(line)
            if shape.has_table:
                for row in shape.table.rows:
                    texts.append(" | ".join(
                        cell.text.strip() for cell in row.cells
                    ))
        notes = ""
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        slides.append({"slide": i + 1, "text": texts, "notes": notes})
    return slides
```

Extracted content can be large. For presentations with 50+ slides, offload to a file and reference it from context rather than injecting the full extraction into the agent's context window.

### Format Conversion

**PPTX → PDF** (requires LibreOffice or Microsoft Office):
```bash
libreoffice --headless --convert-to pdf presentation.pptx
```

**PPTX → PNG per slide** (requires LibreOffice + ImageMagick):
```bash
libreoffice --headless --convert-to png presentation.pptx
```

**PPTX → Markdown** (lightweight extraction, no binary dependency):
```python
slides = extract_slides("presentation.pptx")
lines = []
for s in slides:
    lines.append(f"## Slide {s['slide']}")
    lines.extend(f"- {t}" for t in s["text"])
    if s["notes"]:
        lines.append(f"> Notes: {s['notes']}")
md = "\n".join(lines)
```

### Handling Images and Charts

**Images**: Embedded as binary in `ppt/media/`. Extract with:
```python
for slide in prs.slides:
    for shape in slide.shapes:
        if shape.shape_type == 13:          # MSO_SHAPE_TYPE.PICTURE
            img_bytes = shape.image.blob
            # write or process img_bytes
```

**Charts**: Stored as XML in `ppt/charts/`. The chart XML contains the underlying data table; extract it directly for data recovery:
```python
import zipfile, lxml.etree as ET

with zipfile.ZipFile("presentation.pptx") as z:
    chart_files = [n for n in z.namelist() if n.startswith("ppt/charts/chart")]
    for cf in chart_files:
        tree = ET.fromstring(z.read(cf))
        # parse <c:ser> series elements for data
```

## Practical Guidance

### Agent-Driven Generation Workflow

1. **Prompt the agent for structure, not slides**: ask the agent to produce a JSON `Deck` object conforming to your schema — not to call rendering functions directly.
2. **Validate before rendering**: check slide count, bullet depth (max 2 levels), title length (<80 chars), and bullet length (<120 chars per line).
3. **Render in one deterministic pass**: feed the validated `Deck` to a rendering function that never calls the LLM.
4. **Checkpoint rendered file**: write the PPTX to disk before post-processing so a failed conversion does not require re-generation.

### Slide Content Constraints

Apply these as validation rules before rendering:

| Element | Limit |
|---|---|
| Title | 80 characters |
| Bullet text | 120 characters per line |
| Bullets per slide | 6 top-level (audience attention limit) |
| Sub-bullet depth | 2 levels maximum |
| Slides per section | 5–7 |

### Context Budget for Extraction

A 50-slide deck extracts to roughly 3,000–8,000 tokens of text. Apply the filesystem offloading pattern: write extracted text to a file, pass a compact summary and file path into the agent's context, and use grep for targeted retrieval.

## Examples

**Example 1: Agent generates structured deck, function renders it**

```python
import json
from pptx import Presentation

schema = """
Return a JSON object with this shape:
{
  "title": "string",
  "slides": [
    {
      "layout": "Title and Content",
      "title": "string (<80 chars)",
      "bullets": [{"text": "string (<120 chars)", "level": 0}]
    }
  ]
}
"""

# Step 1: agent produces structure
raw = call_llm(f"Create a 5-slide deck on prompt caching.\n{schema}")
deck = json.loads(raw)

# Step 2: validate
assert all(len(s["title"]) <= 80 for s in deck["slides"])

# Step 3: render
prs = Presentation("template.pptx")
layout_map = {l.name: l for l in prs.slide_layouts}

for s in deck["slides"]:
    layout = layout_map[s["layout"]]
    slide = prs.slides.add_slide(layout)
    slide.placeholders[0].text = s["title"]
    tf = slide.placeholders[1].text_frame
    tf.clear()
    for b in s["bullets"]:
        p = tf.add_paragraph()
        p.text = b["text"]
        p.level = b["level"]

prs.save("output.pptx")
```

**Example 2: Extract and compress a large deck for agent context**

```python
slides = extract_slides("q4_review.pptx")    # 60 slides, ~6k tokens
with open("scratch/deck_extracted.txt", "w") as f:
    for s in slides:
        f.write(f"[Slide {s['slide']}]\n")
        f.write("\n".join(s["text"]) + "\n\n")

summary = call_llm("Summarize this presentation in 5 bullets:\n" + 
                   "\n".join(s["text"][0] for s in slides[:10]))

# Pass to agent:
context = f"Deck extracted to scratch/deck_extracted.txt. Summary:\n{summary}"
```

## Guidelines

1. Always start from a template PPTX; never use `Presentation()` with no argument for branded output
2. Separate content generation from rendering — the agent produces structure, a function renders it
3. Validate bullet depth, length, and count before rendering
4. Offload large extraction results to files; pass summaries and file paths to agent context
5. Enumerate slide layouts before writing generation code to avoid layout index hardcoding
6. Use LibreOffice for format conversion in server environments; avoid COM/win32 dependencies for portability
7. For chart data recovery, parse the XML directly rather than relying on library abstractions

## Gotchas

1. **Placeholder index drift**: Placeholder indices (0, 1, 2...) differ by layout — `placeholders[1]` on a `Title and Content` slide is the body, but on a `Two Content` slide it is the left content pane. Always reference placeholders by `placeholder_format.idx` or iterate by name, not by list position.
2. **Text frame vs run formatting conflict**: Setting `text_frame.text` replaces all runs and loses run-level formatting. Use `paragraph.runs[0].text` when preserving bold/italic, and only use `text_frame.text` for plain replacement.
3. **Missing fonts on export server**: Fonts embedded in the template are referenced by name in XML. If the rendering server lacks those fonts, LibreOffice substitutes silently, producing broken layouts. Install or embed fonts explicitly on the conversion host.
4. **Chart vs picture confusion**: A chart shape has `shape.chart`; a screenshot of a chart is a picture shape (`shape_type == 13`) with no data. Agents often expect to extract data from what is actually a flat image. Inspect `shape.shape_type` before assuming chart data is present.
5. **Empty text frame on add_slide**: `add_slide` clones the layout's placeholders but does not guarantee they have a text frame until accessed. Access `placeholder.text_frame` once before setting runs to trigger frame initialization.
6. **Notes slide vs slide notes**: `slide.notes_slide` always exists even if there are no notes — check `slide.has_notes_slide` first, otherwise iterating creates empty notes slides that bloat file size.
7. **Large media bloating output**: Embedding high-resolution images in every slide produces multi-megabyte PPTX files. Resize images to presentation resolution (1280×720 or 1920×1080) before embedding; `python-pptx` does not resize automatically.
8. **Slide master mutation**: Editing shapes on `prs.slide_master` affects all slides inheriting that master. When agents accidentally target the master instead of a slide, every slide in the deck is modified.

## Integration

This skill connects to:

- filesystem-context - Offload large extraction results to files; load on demand with grep
- tool-design - Wrap PPTX generation and extraction as agent tools with explicit format contracts
- context-compression - Extracted deck text often needs compression before fitting in agent context
- project-development - PPTX generation pipelines benefit from staged, idempotent architecture patterns
- evaluation - Output presentations benefit from LLM-as-judge scoring of slide quality and coherence

## References

Internal references:
- [Generation Patterns](./references/generation-patterns.md) - Read when: implementing multi-layout decks, custom themes, or table/chart insertion

External resources:
- python-pptx documentation — Read when: implementing any non-trivial PPTX manipulation or needing shape type reference
- PptxGenJS documentation — Read when: building Node.js or browser-side presentation generation
- OOXML specification (ECMA-376) — Read when: debugging XML-level issues or implementing features not exposed by libraries
- LibreOffice UNO API — Read when: automating batch conversion on Linux servers without Microsoft Office

---

## Skill Metadata

**Created**: 2026-05-17
**Last Updated**: 2026-05-17
**Author**: Agent Skills for Context Engineering Contributors
**Version**: 1.0.0
