---
name: docx-reformatter
description: >
  Reprofessionalize and reformat messy .docx documents. Use this skill whenever the user
  wants to "重新排版", "优化格式", "帮我排版", "重新整理格式", or generally improve the
  appearance/formatting of a Word document. Also trigger when the user shares a .docx
  and complains about ugly formatting, messy layout, or says the document needs visual
  cleanup — even if they don't explicitly say "reformat". If a .docx file is the primary
  input and the goal is making it look more professional with better structure, use this skill.
  This skill creates a NEW reformatted file alongside the original.
---

# DOCX Reformatter

## Overview

Takes any `.docx` document, extracts its content structure (text + images), analyzes and
reorganizes it into a clean, professional format, and outputs a reformatted copy.

## Dependencies

```bash
pip install python-docx
```

`python-docx` is required. The skill uses it to create the output document with proper
typing, spacing, and structure.

## Workflow

### Step 1: Extract content from the original .docx

A `.docx` file is a ZIP archive. Unpack it to read the XML content:

```bash
# Using Python to unpack
python scripts/unpack_docx.py input.docx unpacked/
```

Read `unpacked/word/document.xml` to extract:
- All text paragraphs and their content
- Image references and their order/position in the document
- Image files from `unpacked/word/media/`
- Any existing heading structure (styleId attributes)

Also inspect `unpacked/word/styles.xml` to understand existing style definitions.

If `scripts/unpack_docx.py` doesn't exist yet, use this inline Python:

```python
import zipfile, os, shutil

docx_path = "input.docx"
extract_dir = "unpacked"

if os.path.exists(extract_dir):
    shutil.rmtree(extract_dir)
os.makedirs(extract_dir, exist_ok=True)

with zipfile.ZipFile(docx_path, 'r') as z:
    z.extractall(extract_dir)

print("Extracted to:", extract_dir)
print("Contents:", os.listdir(extract_dir))
print("Word contents:", os.listdir(os.path.join(extract_dir, 'word')) if os.path.exists(os.path.join(extract_dir, 'word')) else "no word dir")
print("Media:", os.listdir(os.path.join(extract_dir, 'word', 'media')) if os.path.exists(os.path.join(extract_dir, 'word', 'media')) else "no media dir")
```

### Step 2: Analyze and structure the content

Parse the XML to build an ordered list of content items:

```python
import re
from defusedxml.minidom import parseString

doc_path = "unpacked/word/document.xml"
with open(doc_path, encoding="utf-8") as f:
    xml = f.read()

dom = parseString(xml)
paragraphs = dom.getElementsByTagName("w:p")

content_items = []
for p in paragraphs:
    # Extract text
    texts = p.getElementsByTagName("w:t")
    text = "".join(t.firstChild.data for t in texts if t.firstChild)

    # Extract style (if heading, note it)
    p_styles = p.getElementsByTagName("w:pStyle")
    style_id = p_styles[0].getAttribute("w:val") if p_styles else None

    # Extract drawings (images)
    drawings = p.getElementsByTagName("w:drawing")
    has_image = len(drawings) > 0

    # Extract OLE objects
    objects = p.getElementsByTagName("w:object")
    has_ole = len(objects) > 0

    if text.strip() or has_image or has_ole:
        content_items.append({
            "text": text.strip(),
            "style_id": style_id,
            "has_image": has_image,
            "has_ole": has_ole,
        })
```

Now analyze the content to determine:
1. **What is the document title?** — usually the first paragraph, often centered or styled as a heading
2. **What are the natural sections?** — look for numbered items (1., 2., 一、, etc.) or existing heading styles
3. **Where do images belong?** — each image should be placed after its immediately preceding text, with a caption describing it
4. **Which text is key/emphatic?** — look for:
   - Text already marked as bold or red in the original
   - Sentences containing "重点", "注意", "关键", "必须", "重要", "禁止", "❌"等强调性词汇
   - Numbered steps and action items
   - Technical explanations that summarize a concept
5. **How to group loose lists into sections?** — consecutive list items on similar topics form a section; topic shifts mark section boundaries

### Step 3: Create the reformatted document

Use this template to generate the output:

```python
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
import os, glob, re, shutil

doc = Document()

# --- Typography defaults ---
FONT_MAIN = "微软雅黑"
FONT_TITLE = "黑体"
SIZE_NORMAL = Pt(10.5)   # 五号
SIZE_H1 = Pt(16)
SIZE_H2 = Pt(14)
SIZE_TITLE = Pt(22)
SIZE_CAPTION = Pt(9)
IMAGE_WIDTH = Cm(14)

def set_font(run, font_size=SIZE_NORMAL, bold=False, color=None, font_name=None):
    """Apply consistent font settings to a run."""
    name = font_name or FONT_MAIN
    run.font.size = font_size
    run.bold = bold
    run.font.name = name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)
    if color:
        run.font.color.rgb = RGBColor(*color)

def set_paragraph_spacing(p, before=Pt(6), after=Pt(6), line_spacing=1.5):
    """Set paragraph spacing."""
    pf = p.paragraph_format
    pf.space_before = before
    pf.space_after = after
    pf.line_spacing = line_spacing

def add_title(text):
    """Document title — centered, large, bold."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    set_font(r, font_size=SIZE_TITLE, bold=True, font_name=FONT_TITLE)
    set_paragraph_spacing(p, before=Pt(12), after=Pt(18))

def add_heading(text, level=1):
    """Section heading with proper sizing."""
    p = doc.add_paragraph()
    fs = SIZE_H1 if level == 1 else SIZE_H2
    r = p.add_run(text)
    set_font(r, font_size=fs, bold=True)
    set_paragraph_spacing(p, before=Pt(18) if level == 1 else Pt(14), after=Pt(10))
    if level == 1:
        # Add a bottom border line for visual separation
        pPr = p._element.get_or_add_pPr()
        pBdr = pPr.makeelement(qn('w:pBdr'), {})
        bottom = pBdr.makeelement(qn('w:bottom'), {
            qn('w:val'): 'single',
            qn('w:sz'): '12',
            qn('w:space'): '4',
            qn('w:color'): '2E75B6',
        })
        pBdr.appendChild(bottom)
        pPr.appendChild(pBdr)

def add_body(text, bold_key_words=False):
    """Normal body paragraph with optional key-word bolding."""
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r, font_size=SIZE_NORMAL)
    set_paragraph_spacing(p)
    return p, r

def add_bold_body(text, color=None):
    """Important/summary paragraph — bold, optionally red."""
    p = doc.add_paragraph()
    r = p.add_run(text)
    set_font(r, font_size=SIZE_NORMAL, bold=True, color=color)
    set_paragraph_spacing(p, before=Pt(8), after=Pt(8))
    return p

def add_image(image_path, caption=""):
    """Centered image with caption below."""
    if not os.path.exists(image_path):
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    try:
        run = p.add_run()
        run.add_picture(image_path, width=IMAGE_WIDTH)
    except Exception:
        # Fallback: try adding without specific size
        p.add_run(f"[图片: {os.path.basename(image_path)}]")
    set_paragraph_spacing(p, before=Pt(12), after=Pt(4))

    if caption:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = cap.add_run(caption)
        set_font(r, font_size=SIZE_CAPTION, color=(128, 128, 128))
        set_paragraph_spacing(cap, after=Pt(8))

def add_page_break():
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
```

### Step 4: Populate the document

Using the analyzed `content_items` from Step 2, build the new document:

1. **First text item** → `add_title()` — it's the document title
2. **Group remaining items into sections:**
   - Scan for paragraphs that look like section headers (numbered, short, standalone)
   - Each section starts with `add_heading()`, followed by its body text and images
   - **If the document is long** (multiple logical topics), add page breaks (`add_page_break()` or `p.paragraph_format.page_break_before = True`) before major sections
3. **Body text formatting:**
   - Keep all original text content intact — do not rewrite or summarize
   - For sentences containing emphasis words (关键, 注意, 重点, 必须, 重要, 禁止, 建议, 提示), split the run and make that portion **bold**
   - For critical warnings or conclusions (the author's main takeaway, often with !!! or 重复强调), also make it **red** (`color=(255, 0, 0)`)
4. **Images:**
   - Each image goes after its related text with `add_image(path, caption)`
   - Generate captions by summarizing the preceding text in ~10 words (e.g., "猴哥三视图参考图", "风格化提示词示例", "Gemini编剧角色对话截图")
5. **Lists:** Keep the numbering but use proper indentation. If items were flat-numbered in the original, consider whether they belong to the same section or different ones

### Step 5: Save and validate

```python
output_name = "reformatted_" + os.path.basename(original_docx)
doc.save(output_name)
print(f"Saved reformatted document to: {output_name}")
```

Check that:
- All images from the original are included (count them)
- No text content is lost
- Sections are visually separated
- Key points stand out with bold/red

## Formatting guidelines

When deciding what to bold/highlight, think like an editor:
- **Bold** step numbers, tool names, key concepts
- **Bold + Red** warnings, gotchas, limitations the author emphasizes
- **Bold** numbered lists and their leading phrases
- **Don't bold** every other sentence — be selective so emphasis actually means something
- Captions should be brief (< 15 Chinese characters) but descriptive enough that a reader knows what the image shows without reading surrounding text

## Example flow for reference

Input: a 20-paragraph `.docx` where every paragraph is a flat numbered list item, mixing text, images, and asides.

Output structure:
```
[Title — centered, large bold]

一、前期准备与风格确定
  [body text with key phrases bolded]
  [image with caption]
  [more body text]

二、生图与分镜制作
  (page break)
  [body text]
  [image with caption]
  [warning in red bold]

三、难点解析
  (page break)
  [subsection heading]
  [example image — right vs wrong]
  [summary/conclusion in red bold]
```

The AI should **infer** section structure from the content's topic shifts, numbered groupings, and natural breaks — not apply a fixed template. The example above shows the *kind* of structure to aim for, not the actual content.
