import json
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

app = FastAPI(title="Academic Abstract and Presentation Document Service", version="1.0.0")

def parse_obj(raw, name):
    try:
        value = json.loads(raw)
    except Exception:
        raise HTTPException(400, f"{name} must be valid JSON")
    if not isinstance(value, dict):
        raise HTTPException(400, f"{name} must be a JSON object")
    return value

def set_borders(table):
    pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    pr.append(borders)

def cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(str(text))
    r.bold = bold
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def section(doc, heading, text=""):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(heading)
    r.bold = True
    r.font.name = "Arial"
    r.font.size = Pt(11)
    if text:
        p = doc.add_paragraph(text)
        p.paragraph_format.line_spacing = 1.15
        for r in p.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(11)

def find_section(abstract, terms):
    for s in abstract.get("sections", []):
        h = str(s.get("heading", "")).lower()
        if any(t in h for t in terms):
            return str(s.get("text", s.get("content", "")))
    return ""

def build_docx(abstract, spec, extras, path):
    doc = Document()
    sec0 = doc.sections[0]
    sec0.top_margin = Inches(.55)
    sec0.bottom_margin = Inches(.6)
    sec0.left_margin = Inches(.7)
    sec0.right_margin = Inches(.7)
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(11)

    for text, size, bold, underline in [
        ("Adi Shankara Institute of Engineering and Technology", 14, True, False),
        ("Kalady, Ernakulam, Kerala, India", 9, False, False),
        ("Department of Computer Science & Engineering", 12, True, False),
        ("Project Topic Submission Form", 14, True, True)
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.bold = bold
        r.underline = underline

    t = doc.add_table(rows=3, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    t.columns[0].width = Inches(1.45)
    t.columns[1].width = Inches(5.2)
    vals = [
        ("NAME OF THE\nTEAM MEMBERS", extras.get("team_members", "")),
        ("ROLL NO", extras.get("roll_numbers", "")),
        ("CLASS", extras.get("class_name", "S7-CSE-C"))
    ]
    for i, (a, b) in enumerate(vals):
        cell_text(t.cell(i, 0), a, True)
        cell_text(t.cell(i, 1), b, i == 2)
        t.rows[i].height = Inches(.6)
    set_borders(t)

    section(doc, "1. Title of Proposed Project Topic:", abstract.get("title", ""))
    section(doc, "2. Relevance and Brief overview of Area of Project:", find_section(abstract, ["relevance", "brief overview", "area of project"]))
    section(doc, "3. Overview of Literature currently available:", find_section(abstract, ["overview of literature", "literature"]))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Link:")
    r.bold = True
    if extras.get("literature_link"):
        doc.add_paragraph(extras["literature_link"])
    section(doc, "4. References:", find_section(abstract, ["references", "reference"]))

    doc.add_page_break()
    section(doc, "Official Purpose:")
    section(doc, "Recommendation and Comments by Guide:")
    doc.add_paragraph("\n\n")
    section(doc, "Name of Guide:")
    section(doc, "Signature of Guide:")
    section(doc, "Recommendation and Comments by Project Coordinators:")
    doc.add_paragraph("\n\n")
    if spec.get("keywords_required") and abstract.get("keywords"):
        p = doc.add_paragraph()
        r = p.add_run("Keywords: ")
        r.bold = True
        p.add_run(", ".join(map(str, abstract["keywords"])))
    doc.save(path)

@app.get("/health")
def health():
    return {"status": "ok", "service": "academic-abstract-document-service"}

@app.post("/generate/abstract-docx")
async def generate_docx(
    template: UploadFile = File(...),
    payload: str = Form(...),
    output_format: str = Form("docx")
):
    if not (template.filename or "").lower().endswith(".pdf"):
        raise HTTPException(415, "template must be a PDF")
    data = parse_obj(payload, "payload")
    abstract = data.get("abstract") or {}
    spec = data.get("template_spec") or {}
    if not isinstance(abstract, dict):
        raise HTTPException(400, "payload.abstract must be an object")
    if output_format not in ("docx", "pdf"):
        raise HTTPException(400, "output_format must be docx or pdf")
    raw = await template.read()
    if not raw.startswith(b"%PDF"):
        raise HTTPException(400, "Uploaded template is not a valid PDF")
    with tempfile.TemporaryDirectory() as td:
        work = Path(td)
        (work / "source.pdf").write_bytes(raw)
        docx = work / "completed_abstract.docx"
        build_docx(abstract, spec, data, docx)
        result = docx
        media = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        if output_format == "pdf":
            lo = shutil.which("libreoffice") or shutil.which("soffice")
            if not lo:
                raise HTTPException(501, "PDF conversion requires LibreOffice in the deployment image. Request DOCX first.")
            run = subprocess.run(
                [lo, "--headless", "--convert-to", "pdf", "--outdir", td, str(docx)],
                capture_output=True,
                text=True,
                timeout=90
            )
            result = work / "completed_abstract.pdf"
            if run.returncode or not result.exists():
                raise HTTPException(500, "PDF conversion failed: " + run.stderr[-1000:])
            media = "application/pdf"
        fd, dest = tempfile.mkstemp(suffix=result.suffix, prefix="abstract_")
        os.close(fd)
        shutil.copyfile(result, dest)
        return FileResponse(dest, media_type=media, filename=result.name)

@app.post("/docx-to-pdf")
async def convert_docx_to_pdf(file: UploadFile = File(...)):
    if not (file.filename or "").lower().endswith(".docx"):
        raise HTTPException(415, "Input must be a DOCX file")
    lo = shutil.which("libreoffice") or shutil.which("soffice")
    if not lo:
        raise HTTPException(501, "LibreOffice is not installed")
    raw = await file.read()
    if not raw.startswith(b"PK"):
        raise HTTPException(400, "Invalid DOCX file")
    with tempfile.TemporaryDirectory() as td:
        work = Path(td)
        source = work / "input.docx"
        source.write_bytes(raw)
        run = subprocess.run(
            [lo, "--headless", "--convert-to", "pdf", "--outdir", td, str(source)],
            capture_output=True,
            text=True,
            timeout=90
        )
        result = work / "input.pdf"
        if run.returncode != 0 or not result.exists():
            raise HTTPException(500, "PDF conversion failed: " + run.stderr[-1000:])
        fd, dest = tempfile.mkstemp(suffix=".pdf", prefix="abstract_")
        os.close(fd)
        shutil.copyfile(result, dest)
        return FileResponse(dest, media_type="application/pdf", filename="completed_abstract.pdf")


import hmac
import io
import json
import math
import os
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Optional
from fastapi import APIRouter, Depends, File, Form, Header, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from starlette.background import BackgroundTask
router = APIRouter()
PPTX_MEDIA = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
MAX_SLIDES = 60
MAX_BULLETS = 8
MAX_TABLE_ROWS = 12
SLIDE_W_IN, SLIDE_H_IN = (13.333, 7.5)
DEFAULT_PALETTE = {'dark': '16323F', 'primary': '0F766E', 'accent': 'E07A5F', 'tint': 'EDF5F4', 'text': '1F2933', 'muted': '5F6B76', 'white': 'FFFFFF'}
DIAGRAM_FIELDS = {'use_case': 'use_case_diagram', 'er': 'er_diagram', 'class': 'class_diagram'}
DIAGRAM_LABELS = {'use_case': 'Use case diagram', 'er': 'ER diagram', 'class': 'Class diagram'}
_CTRL = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]')
_HEX = re.compile('#?\\b([0-9a-fA-F]{6})\\b')

def check_api_key(x_api_key: Optional[str]=Header(None)):
    expected = os.environ.get('PPTX_SERVICE_API_KEY')
    if expected and (not hmac.compare_digest(x_api_key or '', expected)):
        raise HTTPException(401, 'Invalid or missing X-API-Key header')

def clean(value) -> str:
    return _CTRL.sub('', '' if value is None else str(value)).strip()

def _lum(hex_color: str) -> float:
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (0, 2, 4))
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255

def _mix(hex_a: str, hex_b: str, amount_b: float) -> str:
    a = [int(hex_a[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(hex_b[i:i + 2], 16) for i in (0, 2, 4)]
    return ''.join(('%02X' % round(x * (1 - amount_b) + y * amount_b) for x, y in zip(a, b)))

def rgb(hex_color: str) -> RGBColor:
    return RGBColor.from_string(hex_color)

def fit_font_size(texts, width_in, height_in, sizes, indent_in=0.0, space_after_pt=6):
    usable_w = max(width_in - indent_in, 0.5)
    for size in sizes:
        chars_per_line = max(1, int(usable_w * 72 / (size * 0.53)))
        lines = sum((max(1, math.ceil(len(t) / chars_per_line)) for t in texts))
        needed = lines * size * 1.22 + max(len(texts) - 1, 0) * space_after_pt
        if needed <= height_in * 72 * 0.92:
            return size
    return sizes[-1]

def theme_from_spec(spec: dict):
    palette = dict(DEFAULT_PALETTE)
    font = 'Calibri'
    theme = spec.get('theme') if isinstance(spec, dict) else None
    if isinstance(theme, dict):
        colors = []
        for c in theme.get('colors') or []:
            m = _HEX.search(str(c))
            if m:
                colors.append(m.group(1).upper())
        usable = [c for c in colors if 0.08 < _lum(c) < 0.92]
        if usable:
            palette['primary'] = usable[0]
            if len(usable) > 1 and usable[1] != usable[0]:
                palette['accent'] = usable[1]
            palette['dark'] = _mix(usable[0], '000000', 0.55)
            palette['tint'] = _mix(usable[0], 'FFFFFF', 0.9)
        for f in theme.get('fonts') or []:
            name = re.sub('[^A-Za-z0-9 \\-]', '', clean(f))[:40].strip()
            if name:
                font = name
                break
    return (palette, font)

def normalise_ref(value) -> Optional[str]:
    v = re.sub('[^a-z]', '', clean(value).lower())
    if not v:
        return None
    if v.startswith('usecase'):
        return 'use_case'
    if v in ('er', 'erd', 'erdiagram', 'entityrelationship'):
        return 'er'
    if v.startswith('class'):
        return 'class'
    return None

def normalise_slide(raw: dict, index: int) -> dict:
    bullets = raw.get('bullets') or []
    if isinstance(bullets, str):
        bullets = [bullets]
    bullets = [clean(b) for b in bullets if clean(b)][:MAX_BULLETS]
    table = raw.get('table')
    if isinstance(table, dict) and isinstance(table.get('headers'), list) and table['headers']:
        headers = [clean(h) for h in table['headers']]
        rows = []
        for row in (table.get('rows') or [])[:MAX_TABLE_ROWS]:
            if isinstance(row, (list, tuple)):
                cells = [clean(c) for c in row][:len(headers)]
                cells += [''] * (len(headers) - len(cells))
                rows.append(cells)
        table = {'headers': headers, 'rows': rows} if rows else None
    else:
        table = None
    notes = clean(raw.get('speaker_notes'))
    evidence = [clean(e) for e in raw.get('evidence_ids') or [] if clean(e)]
    if evidence:
        notes = (notes + '\n\n' if notes else '') + 'Sources: ' + ', '.join(evidence)
    return {'number': raw.get('slide_number') if isinstance(raw.get('slide_number'), int) else index, 'layout': clean(raw.get('layout')), 'section': clean(raw.get('section')), 'title': clean(raw.get('title')) or 'Slide %d' % index, 'bullets': bullets, 'table': table, 'diagram': normalise_ref(raw.get('diagram_ref')), 'notes': notes}

def load_diagram(raw: bytes):
    try:
        img = Image.open(io.BytesIO(raw))
        img.load()
    except Exception:
        return None
    if img.mode not in ('RGB', 'RGBA'):
        img = img.convert('RGBA' if 'A' in img.getbands() else 'RGB')
    if max(img.size) > 2400:
        img.thumbnail((2400, 2400))
    out = io.BytesIO()
    img.save(out, format='PNG')
    return (out.getvalue(), img.size[0], img.size[1])

def _style_run(run, size=None, color=None, font=None, bold=None, italic=None):
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = rgb(color)
    if font:
        run.font.name = font
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic

def add_textbox(slide, name, x, y, w, h, text, size, color, font, bold=False, italic=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    _style_run(run, size, color, font, bold, italic)
    return box

def set_bullets_xml(paragraph, indent_in=0.3):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set('marL', str(int(Inches(indent_in))))
    pPr.set('indent', str(-int(Inches(indent_in))))
    for tag in ('a:buNone', 'a:buChar', 'a:buAutoNum', 'a:buFont'):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    bu_font = pPr.makeelement(qn('a:buFont'), {'typeface': 'Arial'})
    bu_char = pPr.makeelement(qn('a:buChar'), {'char': '•'})
    pPr.append(bu_font)
    pPr.append(bu_char)

def fill_bullets(text_frame, bullets, size=None, color=None, font=None, force_bullets=False):
    for i, text in enumerate(bullets):
        p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
        if size:
            p.space_after = Pt(6)
        if force_bullets:
            set_bullets_xml(p)
        run = p.add_run()
        run.text = text
        _style_run(run, size, color, font)

def add_picture_block(slide, diagram, ref, x, y, w, h, ctx, warnings):
    label = DIAGRAM_LABELS.get(ref, 'Diagram')
    if ctx['styled']:
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        card.name = 'Diagram card'
        card.adjustments[0] = 0.03
        card.fill.solid()
        card.fill.fore_color.rgb = rgb(ctx['palette']['tint'])
        card.line.fill.background()
        card.shadow.inherit = False
    pad = 0.2 if ctx['styled'] else 0.0
    bx, by, bw, bh = (x + pad, y + pad, w - 2 * pad, h - 2 * pad)
    if diagram is None:
        warnings.append('%s was not supplied' % label)
        add_textbox(slide, 'Diagram missing', bx, by, bw, bh, label + ' not available', 16, ctx['palette']['muted'], ctx['font'], italic=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return
    png, iw, ih = diagram
    ratio = iw / ih
    pw, ph = (bw, bw / ratio)
    if ph > bh:
        ph, pw = (bh, bh * ratio)
    pic = slide.shapes.add_picture(io.BytesIO(png), Inches(bx + (bw - pw) / 2), Inches(by + (bh - ph) / 2), Inches(pw), Inches(ph))
    pic.name = label
    pic._element.nvPicPr.cNvPr.set('descr', label)

def add_table_block(slide, table, x, y, w, h, ctx):
    headers, rows = (table['headers'], table['rows'])
    ncols, nrows = (len(headers), len(rows) + 1)
    size = 14 if ncols <= 3 and nrows <= 7 else 12 if ncols <= 5 and nrows <= 10 else 11
    row_h = min(0.6, h / nrows)
    frame = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(row_h * nrows))
    frame.name = 'Table'
    tbl = frame.table
    tbl.first_row = True
    tbl.horz_banding = False
    for c in range(ncols):
        tbl.columns[c].width = Emu(int(Inches(w) / ncols))
    for r, row in enumerate([headers] + rows):
        tbl.rows[r].height = Inches(row_h)
        for c, value in enumerate(row):
            cell = tbl.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.04)
            tf = cell.text_frame
            tf.word_wrap = True
            run = tf.paragraphs[0].add_run()
            run.text = value
            if ctx['styled']:
                pal = ctx['palette']
                cell.fill.solid()
                if r == 0:
                    cell.fill.fore_color.rgb = rgb(pal['primary'])
                    _style_run(run, size, pal['white'], ctx['font'], True)
                else:
                    cell.fill.fore_color.rgb = rgb(pal['tint'] if r % 2 else pal['white'])
                    _style_run(run, size, pal['text'], ctx['font'], False)
            else:
                _style_run(run, size)

def compose_content(slide, data, area, ctx, write_bullets, warnings):
    x, y, w, h = area
    gap = 0.3
    bullets, table = (data['bullets'], data['table'])
    ref = data['diagram']
    diagram = ctx['diagrams'].get(ref) if ref else None
    has_media = ref is not None
    if has_media:
        has_text = bool(bullets or table)
        lw = w * 0.42 if has_text else 0
        left = (x, y, lw, h)
        right = (x + lw + (gap if has_text else 0), y, w - lw - (gap if has_text else 0), h)
    else:
        left = area
    lx, ly, lw_, lh = left
    if lw_ > 0:
        if bullets and table:
            bh = lh * 0.42
            write_bullets(lx, ly, lw_, bh)
            add_table_block(slide, table, lx, ly + bh + gap, lw_, lh - bh - gap, ctx)
        elif bullets:
            write_bullets(lx, ly, lw_, lh)
        elif table:
            add_table_block(slide, table, lx, ly, lw_, lh, ctx)
    if has_media:
        add_picture_block(slide, diagram, ref, *right, ctx, warnings)

def build_title_slide_default(prs, data, ctx):
    pal, font = (ctx['palette'], ctx['font'])
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(pal['dark'])
    for name, x, y, d, color in (('Motif large', 8.6, 1.4, 4.2, pal['primary']), ('Motif small', 7.9, 4.7, 1.3, pal['accent'])):
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
        circle.name = name
        circle.fill.solid()
        circle.fill.fore_color.rgb = rgb(color)
        circle.line.fill.background()
        circle.shadow.inherit = False
    size = fit_font_size([data['title']], 7.2, 2.4, [44, 40, 36, 32, 28])
    add_textbox(slide, 'Title', 0.8, 1.7, 7.2, 2.4, data['title'], size, pal['white'], font, bold=True, anchor=MSO_ANCHOR.BOTTOM)
    if data['bullets']:
        sub = ' · '.join(data['bullets'][:3]) if len(' '.join(data['bullets'][:3])) < 140 else data['bullets'][0]
        add_textbox(slide, 'Subtitle', 0.8, 4.4, 7.2, 1.8, sub, 20, pal['tint'], font)
    return slide

def build_content_slide_default(prs, data, ctx, warnings):
    pal, font = (ctx['palette'], ctx['font'])
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.6), Inches(0.6), Inches(0.75), Inches(0.75))
    badge.name = 'Slide number'
    badge.fill.solid()
    badge.fill.fore_color.rgb = rgb(pal['primary'])
    badge.line.fill.background()
    badge.shadow.inherit = False
    btf = badge.text_frame
    btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
    btf.vertical_anchor = MSO_ANCHOR.MIDDLE
    bp = btf.paragraphs[0]
    bp.alignment = PP_ALIGN.CENTER
    brun = bp.add_run()
    brun.text = str(data['number'])
    _style_run(brun, 18, pal['white'], font, True)
    if data['section']:
        add_textbox(slide, 'Section', 1.65, 0.5, 10.5, 0.3, data['section'].upper(), 12, pal['primary'], font, bold=True)
    tsize = fit_font_size([data['title']], 11.0, 1.0, [32, 28, 26, 24, 22])
    add_textbox(slide, 'Title', 1.65, 0.85, 11.0, 1.0, data['title'], tsize, pal['dark'], font, bold=True, anchor=MSO_ANCHOR.TOP)

    def write_bullets(x, y, w, h):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        card.name = 'Text card'
        card.adjustments[0] = 0.03
        card.fill.solid()
        card.fill.fore_color.rgb = rgb(pal['tint'])
        card.line.fill.background()
        card.shadow.inherit = False
        pad = 0.3
        size = fit_font_size(data['bullets'], w - 2 * pad, h - 2 * pad, [22, 20, 18, 16, 14], indent_in=0.3)
        box = slide.shapes.add_textbox(Inches(x + pad), Inches(y + pad), Inches(w - 2 * pad), Inches(h - 2 * pad))
        box.name = 'Body'
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        fill_bullets(tf, data['bullets'], size, pal['text'], font, force_bullets=True)
    compose_content(slide, data, (0.6, 2.0, 12.13, 4.95), ctx, write_bullets, warnings)
    return slide

def pptx_bytes_from_template(raw: bytes) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(raw))
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            blob = src.read(item.filename)
            if item.filename == '[Content_Types].xml':
                blob = blob.replace(b'presentationml.template.main+xml', b'presentationml.presentation.main+xml')
            dst.writestr(item, blob)
    return out.getvalue()

def open_template(raw: bytes, filename: str):
    if raw.startswith(b'%PDF'):
        return None
    if not raw.startswith(b'PK'):
        raise HTTPException(415, 'template must be a .pptx, .potx or PDF file')
    try:
        return Presentation(io.BytesIO(pptx_bytes_from_template(raw)))
    except Exception as exc:
        raise HTTPException(400, 'Could not open the template as PowerPoint: %s' % exc)

def clear_slides(prs):
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)
_TITLE_KINDS = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
_BODY_KINDS = (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT)

def _layout_kinds(layout):
    return {ph.placeholder_format.type for ph in layout.placeholders}

def pick_layout(prs, data, is_first):
    layouts = list(prs.slide_layouts)
    wanted = data['layout'].lower()
    if wanted:
        for lay in layouts:
            if lay.name.lower() == wanted:
                return lay
    if is_first:
        for lay in layouts:
            if 'title slide' in lay.name.lower():
                return lay
        return layouts[0]

    def usable(lay):
        kinds = _layout_kinds(lay)
        return any((k in kinds for k in _TITLE_KINDS)) and any((k in kinds for k in _BODY_KINDS))
    for key in ('title and content', 'content'):
        for lay in layouts:
            if key in lay.name.lower() and usable(lay):
                return lay
    for lay in layouts:
        if usable(lay):
            return lay
    return layouts[min(1, len(layouts) - 1)]

def _geometry_in(shape, fallback):
    try:
        if None not in (shape.left, shape.top, shape.width, shape.height):
            return (shape.left / 914400, shape.top / 914400, shape.width / 914400, shape.height / 914400)
    except Exception:
        pass
    return fallback

def build_slide_from_template(prs, data, ctx, is_first, warnings):
    slide = prs.slides.add_slide(pick_layout(prs, data, is_first))
    sw, sh = (prs.slide_width / 914400, prs.slide_height / 914400)
    used = set()
    title_shape = slide.shapes.title
    if title_shape is not None:
        used.add(title_shape.shape_id)
        run = title_shape.text_frame.paragraphs[0].add_run()
        run.text = data['title']
        if len(data['title']) > 70:
            run.font.size = Pt(24)
    else:
        add_textbox(slide, 'Title', 0.6, 0.4, sw - 1.2, 1.0, data['title'], 30, ctx['palette']['dark'], ctx['font'], bold=True)
    body_kinds = _BODY_KINDS + (PP_PLACEHOLDER.SUBTITLE,) if is_first else _BODY_KINDS
    body = next((ph for ph in slide.placeholders if ph.placeholder_format.type in body_kinds and ph.shape_id not in used), None)
    default_area = (0.6, 1.8, sw - 1.2, sh - 2.4)
    area = _geometry_in(body, default_area) if body is not None else default_area
    if is_first:
        if body is not None and data['bullets']:
            used.add(body.shape_id)
            fill_bullets(body.text_frame, data['bullets'][:3])
    else:

        def write_bullets(x, y, w, h):
            target = body
            if target is None:
                target = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
                target.name = 'Body'
                target.text_frame.word_wrap = True
                fill_bullets(target.text_frame, data['bullets'], 18, ctx['palette']['text'], ctx['font'], force_bullets=True)
                return
            used.add(target.shape_id)
            target.left, target.top, target.width, target.height = (Inches(x), Inches(y), Inches(w), Inches(h))
            size = fit_font_size(data['bullets'], w, h, [24, 22, 20, 18, 16, 14], indent_in=0.4)
            fill_bullets(target.text_frame, data['bullets'], size)
        compose_content(slide, data, area, ctx, write_bullets, warnings)
    for ph in list(slide.placeholders):
        if ph.shape_id not in used:
            ph._element.getparent().remove(ph._element)
    return slide

def build_deck(template_raw, template_name, spec, slides_raw, diagrams):
    warnings = []
    prs = open_template(template_raw, template_name)
    use_template = prs is not None
    palette, font = theme_from_spec(spec)
    if use_template:
        clear_slides(prs)
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = (Inches(SLIDE_W_IN), Inches(SLIDE_H_IN))
        warnings.append('PDF template cannot be filled; built a standard 16:9 deck (upload a .pptx/.potx template to reuse its layouts)')
    ctx = {'palette': palette, 'font': font, 'styled': not use_template, 'diagrams': diagrams}
    for i, raw in enumerate(slides_raw, start=1):
        data = normalise_slide(raw, i)
        is_first = i == 1
        if use_template:
            slide = build_slide_from_template(prs, data, ctx, is_first, warnings)
        elif is_first:
            slide = build_title_slide_default(prs, data, ctx)
        else:
            slide = build_content_slide_default(prs, data, ctx, warnings)
        if data['notes']:
            slide.notes_slide.notes_text_frame.text = data['notes']
    return (prs, warnings)

def _remove_quietly(path: str):
    try:
        os.remove(path)
    except OSError:
        pass

async def _read_diagram(upload: Optional[UploadFile], field: str, warnings: list):
    if upload is None or not getattr(upload, 'filename', None):
        return None
    loaded = load_diagram(await upload.read())
    if loaded is None:
        warnings.append('%s is not a supported raster image (PNG/JPG/GIF/BMP/TIFF/WebP)' % field)
    return loaded

@router.post('/fill-pptx', dependencies=[Depends(check_api_key)])
async def fill_pptx(template: UploadFile=File(...), payload: str=Form(...), use_case_diagram: Optional[UploadFile]=File(None), er_diagram: Optional[UploadFile]=File(None), class_diagram: Optional[UploadFile]=File(None)):
    try:
        data = json.loads(payload)
    except Exception:
        raise HTTPException(400, 'payload must be valid JSON')
    if not isinstance(data, dict):
        raise HTTPException(400, 'payload must be a JSON object')
    slides = data.get('slides')
    if not isinstance(slides, list) or not slides:
        raise HTTPException(400, 'payload.slides must be a non-empty list')
    if len(slides) > MAX_SLIDES:
        raise HTTPException(400, 'payload.slides has more than %d slides' % MAX_SLIDES)
    if not all((isinstance(s, dict) for s in slides)):
        raise HTTPException(400, 'every item in payload.slides must be an object')
    spec = data.get('template_spec') if isinstance(data.get('template_spec'), dict) else {}
    template_raw = await template.read()
    if not template_raw:
        raise HTTPException(400, 'template file is empty')
    upload_warnings = []
    diagrams = {'use_case': await _read_diagram(use_case_diagram, 'use_case_diagram', upload_warnings), 'er': await _read_diagram(er_diagram, 'er_diagram', upload_warnings), 'class': await _read_diagram(class_diagram, 'class_diagram', upload_warnings)}
    prs, warnings = await run_in_threadpool(build_deck, template_raw, template.filename or '', spec, slides, {k: v for k, v in diagrams.items() if v is not None})
    warnings = upload_warnings + warnings
    fd, dest = tempfile.mkstemp(suffix='.pptx', prefix='presentation_')
    os.close(fd)
    prs.save(dest)
    headers = {}
    if warnings:
        headers['X-Pptx-Warnings'] = '; '.join(warnings).encode('ascii', 'ignore').decode()[:900]
    return FileResponse(dest, media_type=PPTX_MEDIA, filename='presentation.pptx', headers=headers, background=BackgroundTask(_remove_quietly, dest))

app.include_router(router)
