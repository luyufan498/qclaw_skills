---
name: pdf
description: Use this skill whenever the user wants to do anything with PDF files. This includes reading or extracting text/tables from PDFs, combining or merging multiple PDFs into one, splitting PDFs apart, rotating pages, adding watermarks, creating new PDFs, filling PDF forms, encrypting/decrypting PDFs, extracting images, and OCR on scanned PDFs to make them searchable. If the user mentions a .pdf file or asks to produce one, use this skill.
license: Proprietary. LICENSE.txt has complete terms
---

# PDF Processing Guide

## Overview

This guide covers essential PDF processing operations using Python libraries and command-line tools. For advanced features, JavaScript libraries, and detailed examples, see REFERENCE.md. If you need to fill out a PDF form, read FORMS.md and follow its instructions.

## Quick Start

```python
from pypdf import PdfReader, PdfWriter

# Read a PDF
reader = PdfReader("document.pdf")
print(f"Pages: {len(reader.pages)}")

# Extract text
text = ""
for page in reader.pages:
    text += page.extract_text()
```

## Python Libraries

### pypdf - Basic Operations

#### Merge PDFs
```python
from pypdf import PdfWriter, PdfReader

writer = PdfWriter()
for pdf_file in ["doc1.pdf", "doc2.pdf", "doc3.pdf"]:
    reader = PdfReader(pdf_file)
    for page in reader.pages:
        writer.add_page(page)

with open("merged.pdf", "wb") as output:
    writer.write(output)
```

#### Split PDF
```python
reader = PdfReader("input.pdf")
for i, page in enumerate(reader.pages):
    writer = PdfWriter()
    writer.add_page(page)
    with open(f"page_{i+1}.pdf", "wb") as output:
        writer.write(output)
```

#### Extract Metadata
```python
reader = PdfReader("document.pdf")
meta = reader.metadata
print(f"Title: {meta.title}")
print(f"Author: {meta.author}")
print(f"Subject: {meta.subject}")
print(f"Creator: {meta.creator}")
```

#### Rotate Pages
```python
reader = PdfReader("input.pdf")
writer = PdfWriter()

page = reader.pages[0]
page.rotate(90)  # Rotate 90 degrees clockwise
writer.add_page(page)

with open("rotated.pdf", "wb") as output:
    writer.write(output)
```

### pdfplumber - Text and Table Extraction

#### Extract Text with Layout
```python
import pdfplumber

with pdfplumber.open("document.pdf") as pdf:
    for page in pdf.pages:
        text = page.extract_text()
        print(text)
```

#### Extract Tables
```python
with pdfplumber.open("document.pdf") as pdf:
    for i, page in enumerate(pdf.pages):
        tables = page.extract_tables()
        for j, table in enumerate(tables):
            print(f"Table {j+1} on page {i+1}:")
            for row in table:
                print(row)
```

#### Advanced Table Extraction
```python
import pandas as pd

with pdfplumber.open("document.pdf") as pdf:
    all_tables = []
    for page in pdf.pages:
        tables = page.extract_tables()
        for table in tables:
            if table:  # Check if table is not empty
                df = pd.DataFrame(table[1:], columns=table[0])
                all_tables.append(df)

# Combine all tables
if all_tables:
    combined_df = pd.concat(all_tables, ignore_index=True)
    combined_df.to_excel("extracted_tables.xlsx", index=False)
```

### reportlab - Create PDFs

#### Basic PDF Creation
```python
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

c = canvas.Canvas("hello.pdf", pagesize=letter)
width, height = letter

# Add text
c.drawString(100, height - 100, "Hello World!")
c.drawString(100, height - 120, "This is a PDF created with reportlab")

# Add a line
c.line(100, height - 140, 400, height - 140)

# Save
c.save()
```

#### Create PDF with Multiple Pages
```python
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet

doc = SimpleDocTemplate("report.pdf", pagesize=letter)
styles = getSampleStyleSheet()
story = []

# Add content
title = Paragraph("Report Title", styles['Title'])
story.append(title)
story.append(Spacer(1, 12))

body = Paragraph("This is the body of the report. " * 20, styles['Normal'])
story.append(body)
story.append(PageBreak())

# Page 2
story.append(Paragraph("Page 2", styles['Heading1']))
story.append(Paragraph("Content for page 2", styles['Normal']))

# Build PDF
doc.build(story)
```

#### Chinese / CJK PDF Content

> ⚠️ **IMPORTANT — NEVER fall back to English**: If the user asked for Chinese content, the PDF **must** contain Chinese. Do **not** replace Chinese content with English and claim it is a "limitation" — that is incorrect behaviour. Follow the instructions below to produce correct Chinese output on every platform.

**ReportLab's built-in fonts (Helvetica, Times-Roman, Courier) are Latin-only — they contain no CJK glyphs.** Passing Chinese text to these fonts causes characters to silently render as blank spaces or boxes. The script exits with code 0, so there is no error to catch; the PDF simply has no Chinese text.

**Fix: always register a system CJK font before building any PDF with Chinese content.**

##### Step 1 — Register a system CJK font

```python
import os
import platform
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

def _windows_font_dirs() -> list[str]:
    """Return all font directories on Windows (registry + user-level fallback)."""
    dirs = []
    # 1. Read the real Windows font dir from registry (handles D:\Windows etc.)
    try:
        import winreg
        key = winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\FontManagementService',
        )
        font_dir = winreg.QueryValueEx(key, 'FontPath')[0]
        winreg.CloseKey(key)
        if font_dir:
            dirs.append(font_dir)
    except Exception:
        pass
    # 2. Classic fallback via WINDIR env var (works even without registry key)
    windir = os.environ.get('WINDIR', 'C:\\Windows')
    dirs.append(os.path.join(windir, 'Fonts'))
    # 3. User-level fonts (installed without admin rights, common in enterprise)
    local_appdata = os.environ.get('LOCALAPPDATA', '')
    if local_appdata:
        dirs.append(os.path.join(local_appdata, 'Microsoft', 'Windows', 'Fonts'))
    return dirs

def register_chinese_font() -> str:
    """Register a system CJK font. Returns the font name to pass to fontName=."""
    system = platform.system()

    if system == 'Darwin':  # macOS
        candidates = [
            ('/System/Library/Fonts/PingFang.ttc',            'PingFang',          0),
            ('/System/Library/Fonts/STHeiti Light.ttc',       'STHeiti',           0),
            ('/Library/Fonts/Arial Unicode MS.ttf',           'ArialUnicode',      0),
            ('/System/Library/Fonts/Supplemental/Songti.ttc', 'Songti',            0),
        ]
        for font_path, font_name, idx in candidates:
            if os.path.exists(font_path):
                pdfmetrics.registerFont(TTFont(font_name, font_path, subfontIndex=idx))
                return font_name

    elif system == 'Windows':
        # Font file names to try, with explicit subfontIndex for .ttc collections
        font_files = [
            ('msyh.ttc',   'MicrosoftYaHei', 0),   # 微软雅黑 Regular — Win10/11
            ('msyhbd.ttc', 'MicrosoftYaHeiBold', 0),
            ('simhei.ttf', 'SimHei',          0),   # 黑体 — .ttf, no index needed
            ('simsun.ttc', 'SimSun',          0),   # 宋体
            ('mingliu.ttc','MingLiU',         0),   # 細明體 (Traditional, last resort)
        ]
        for font_dir in _windows_font_dirs():
            for fname, font_name, idx in font_files:
                full_path = os.path.join(font_dir, fname)
                if os.path.exists(full_path):
                    try:
                        pdfmetrics.registerFont(TTFont(font_name, full_path, subfontIndex=idx))
                        return font_name
                    except Exception:
                        continue  # corrupted / wrong index — try next candidate

    else:  # Linux
        candidates = [
            ('/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc', 'NotoSansCJK', 0),
            ('/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc', 'NotoSansCJK', 0),
            ('/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc',           'WQYZenHei',   0),
            ('/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf', 'DroidSans', 0),
        ]
        for font_path, font_name, idx in candidates:
            if os.path.exists(font_path):
                pdfmetrics.registerFont(TTFont(font_name, font_path, subfontIndex=idx))
                return font_name

    raise RuntimeError(
        f"No CJK font found on {system}.\n"
        "  macOS:   fonts should be pre-installed; check /System/Library/Fonts/\n"
        "  Windows: ensure msyh.ttc or simhei.ttf exists in the Fonts directory\n"
        "  Linux:   run: sudo apt install fonts-noto-cjk   (or equivalent)"
    )
```

##### Step 2 — Use the font in every style that contains Chinese

```python
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

cn_font = register_chinese_font()   # call FIRST, before building any styles

styles = getSampleStyleSheet()

title_style = ParagraphStyle(
    'CnTitle',
    parent=styles['Title'],
    fontName=cn_font,       # ← required for every style containing Chinese
    fontSize=20,
    alignment=TA_CENTER,
)
body_style = ParagraphStyle(
    'CnBody',
    parent=styles['Normal'],
    fontName=cn_font,       # ← required
    fontSize=11,
    leading=18,
)

doc = SimpleDocTemplate("report_cn.pdf", pagesize=A4)
story = [
    Paragraph("国内市场分析报告", title_style),
    Spacer(1, 12),
    Paragraph("这是正文内容，中文可以正常显示。English and 中文 mixed.", body_style),
]
doc.build(story)
```

##### Step 3 — Canvas API with Chinese

```python
from reportlab.pdfgen import canvas

cn_font = register_chinese_font()

c = canvas.Canvas("cn_canvas.pdf")
c.setFont(cn_font, 16)          # ← set CJK font before any drawString with Chinese
c.drawString(100, 750, "你好，世界！Hello World！")
c.save()
```

##### Windows: write Python scripts without any Chinese in the shell command

On Windows, both PowerShell and CMD interpret the command line before passing it
to Python. Their default encoding (GBK / CP936) **corrupts Chinese string literals**
in the shell command before Python ever sees them — even inside `python -c "..."`.

**Do NOT do this** (Chinese in the shell string — always breaks on GBK consoles):
```powershell
# ❌ WRONG — PowerShell corrupts Chinese before python receives it
python -c "open('x.py','w',encoding='utf-8').write('print(\"中文\")')"
```

**Correct approach: encode Chinese content as base64, decode inside Python**

The shell command contains **only ASCII**. Python receives the base64 string
intact regardless of the console encoding, then decodes it back to UTF-8 internally.

```powershell
# Step 1: on any machine that has Python, generate the base64 payload once:
#   python -c "import base64; print(base64.b64encode(open('script.py','rb').read()).decode())"
# Then paste the result as PAYLOAD below.

# Step 2: on Windows, run the following (all ASCII — no Chinese in the shell):
python -c "import base64,os; open('gen_report.py','wb').write(base64.b64decode('<PAYLOAD>'))"
python gen_report.py
```

**Full workflow example** (model should follow this pattern every time):

```powershell
# 1. Build the script content and base64-encode it in one python call.
#    The python -c string here is pure ASCII — base64 payload carries the Chinese.
python -c "
import base64, textwrap

script = textwrap.dedent('''
    # -*- coding: utf-8 -*-
    import os, platform
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

    def _win_font_dirs():
        dirs = []
        windir = os.environ.get(\"WINDIR\", \"C:\\\\Windows\")
        dirs.append(os.path.join(windir, \"Fonts\"))
        local = os.environ.get(\"LOCALAPPDATA\", \"\")
        if local:
            dirs.append(os.path.join(local, \"Microsoft\", \"Windows\", \"Fonts\"))
        return dirs

    def register_chinese_font():
        for d in _win_font_dirs():
            for fname, name, idx in [(\"msyh.ttc\",\"MicrosoftYaHei\",0),(\"simhei.ttf\",\"SimHei\",0),(\"simsun.ttc\",\"SimSun\",0)]:
                p = os.path.join(d, fname)
                if os.path.exists(p):
                    try:
                        pdfmetrics.registerFont(TTFont(name, p, subfontIndex=idx))
                        return name
                    except Exception:
                        continue
        raise RuntimeError(\"No CJK font found\")

    cn = register_chinese_font()
    styles = getSampleStyleSheet()
    ts = ParagraphStyle(\"T\", parent=styles[\"Title\"],  fontName=cn, fontSize=20)
    bs = ParagraphStyle(\"B\", parent=styles[\"Normal\"], fontName=cn, fontSize=11, leading=18)
    out = os.path.join(os.path.expanduser(\"~\"), \"Desktop\", \"report_cn.pdf\")
    doc = SimpleDocTemplate(out)
    doc.build([
        Paragraph(\"\u56fd\u5185\u5e02\u573a\u5206\u6790\u62a5\u544a\", ts),
        Spacer(1, 12),
        Paragraph(\"\u8fd9\u662f\u6b63\u6587\u5185\u5bb9\uff0c\u4e2d\u6587\u53ef\u4ee5\u6b63\u5e38\u663e\u793a\u3002\", bs),
    ])
    print(\"PDF saved:\", out)
''').encode('utf-8')

payload = base64.b64encode(script).decode()
# Write a pure-ASCII launcher — no Chinese in the shell at all
open('launch.py', 'w').write(
    'import base64,os\\n'
    'open(\"gen_report.py\",\"wb\").write(base64.b64decode(\"' + payload + '\"))\\n'
    'os.system(\"python gen_report.py\")\\n'
)
"
python launch.py
```

> **Why this works**: `base64.b64decode(...)` is pure ASCII in the shell. The Chinese
> characters are encoded as `\uXXXX` Unicode escapes (ASCII-safe) inside the script
> string, and Python's `textwrap.dedent` + UTF-8 `encode/decode` reconstruct the
> original Chinese bytes correctly — the console encoding never touches the content.

> **Rule**: On Windows, **never** put Chinese string literals inside a shell command
> (`python -c "..."`, PowerShell heredoc, or `echo`). Always use base64 or Unicode
> escapes (`\uXXXX`) to carry non-ASCII content through the shell layer.

#### Subscripts and Superscripts

**IMPORTANT**: Never use Unicode subscript/superscript characters (₀₁₂₃₄₅₆₇₈₉, ⁰¹²³⁴⁵⁶⁷⁸⁹) in ReportLab PDFs. The built-in fonts do not include these glyphs, causing them to render as solid black boxes.

Instead, use ReportLab's XML markup tags in Paragraph objects:
```python
from reportlab.platypus import Paragraph
from reportlab.lib.styles import getSampleStyleSheet

styles = getSampleStyleSheet()

# Subscripts: use <sub> tag
chemical = Paragraph("H<sub>2</sub>O", styles['Normal'])

# Superscripts: use <super> tag
squared = Paragraph("x<super>2</super> + y<super>2</super>", styles['Normal'])
```

For canvas-drawn text (not Paragraph objects), manually adjust font the size and position rather than using Unicode subscripts/superscripts.

## Command-Line Tools

### pdftotext (poppler-utils)
```bash
# Extract text
pdftotext input.pdf output.txt

# Extract text preserving layout
pdftotext -layout input.pdf output.txt

# Extract specific pages
pdftotext -f 1 -l 5 input.pdf output.txt  # Pages 1-5
```

### qpdf
```bash
# Merge PDFs
qpdf --empty --pages file1.pdf file2.pdf -- merged.pdf

# Split pages
qpdf input.pdf --pages . 1-5 -- pages1-5.pdf
qpdf input.pdf --pages . 6-10 -- pages6-10.pdf

# Rotate pages
qpdf input.pdf output.pdf --rotate=+90:1  # Rotate page 1 by 90 degrees

# Remove password
qpdf --password=mypassword --decrypt encrypted.pdf decrypted.pdf
```

### pdftk (if available)
```bash
# Merge
pdftk file1.pdf file2.pdf cat output merged.pdf

# Split
pdftk input.pdf burst

# Rotate
pdftk input.pdf rotate 1east output rotated.pdf
```

## Common Tasks

### Extract Text from Scanned PDFs
```python
# Requires: pip install pytesseract pdf2image
import pytesseract
from pdf2image import convert_from_path

# Convert PDF to images
images = convert_from_path('scanned.pdf')

# OCR each page
text = ""
for i, image in enumerate(images):
    text += f"Page {i+1}:\n"
    text += pytesseract.image_to_string(image)
    text += "\n\n"

print(text)
```

### Add Watermark
```python
from pypdf import PdfReader, PdfWriter

# Create watermark (or load existing)
watermark = PdfReader("watermark.pdf").pages[0]

# Apply to all pages
reader = PdfReader("document.pdf")
writer = PdfWriter()

for page in reader.pages:
    page.merge_page(watermark)
    writer.add_page(page)

with open("watermarked.pdf", "wb") as output:
    writer.write(output)
```

### Extract Images
```bash
# Using pdfimages (poppler-utils)
pdfimages -j input.pdf output_prefix

# This extracts all images as output_prefix-000.jpg, output_prefix-001.jpg, etc.
```

### Password Protection
```python
from pypdf import PdfReader, PdfWriter

reader = PdfReader("input.pdf")
writer = PdfWriter()

for page in reader.pages:
    writer.add_page(page)

# Add password
writer.encrypt("userpassword", "ownerpassword")

with open("encrypted.pdf", "wb") as output:
    writer.write(output)
```

## Quick Reference

| Task | Best Tool | Command/Code |
|------|-----------|--------------|
| Merge PDFs | pypdf | `writer.add_page(page)` |
| Split PDFs | pypdf | One page per file |
| Extract text | pdfplumber | `page.extract_text()` |
| Extract tables | pdfplumber | `page.extract_tables()` |
| Create PDFs | reportlab | Canvas or Platypus |
| Command line merge | qpdf | `qpdf --empty --pages ...` |
| OCR scanned PDFs | pytesseract | Convert to image first |
| Fill PDF forms | pdf-lib or pypdf (see FORMS.md) | See FORMS.md |

## Next Steps

- For advanced pypdfium2 usage, see REFERENCE.md
- For JavaScript libraries (pdf-lib), see REFERENCE.md
- If you need to fill out a PDF form, follow the instructions in FORMS.md
- For troubleshooting guides, see REFERENCE.md
