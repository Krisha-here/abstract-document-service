import json, shutil, subprocess, tempfile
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

app = FastAPI(title="Academic Abstract Document Service", version="1.0.0")

def parse_obj(raw, name):
    try: value = json.loads(raw)
    except Exception: raise HTTPException(400, f"{name} must be valid JSON")
    if not isinstance(value, dict): raise HTTPException(400, f"{name} must be a JSON object")
    return value

def set_borders(table):
    pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top","left","bottom","right","insideH","insideV"):
        el = OxmlElement("w:"+edge)
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "8"); el.set(qn("w:color"), "000000")
        borders.append(el)
    pr.append(borders)

def cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(str(text)); r.bold = bold; r.font.name = "Times New Roman"; r.font.size = Pt(10)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def section(doc, heading, text=""):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12); p.paragraph_format.space_after = Pt(4)
    r = p.add_run(heading); r.bold = True; r.font.name = "Arial"; r.font.size = Pt(11)
    if text:
        p = doc.add_paragraph(text)
        p.paragraph_format.line_spacing = 1.15
        for r in p.runs: r.font.name = "Times New Roman"; r.font.size = Pt(11)

def find_section(abstract, terms):
    for s in abstract.get("sections", []):
        h = str(s.get("heading","")).lower()
        if any(t in h for t in terms):
            return str(s.get("text", s.get("content","")))
    return ""

def build_docx(abstract, spec, extras, path):
    doc = Document()
    sec0 = doc.sections[0]
    sec0.top_margin=Inches(.55); sec0.bottom_margin=Inches(.6)
    sec0.left_margin=Inches(.7); sec0.right_margin=Inches(.7)
    doc.styles["Normal"].font.name="Times New Roman"
    doc.styles["Normal"].font.size=Pt(11)

    for text, size, bold, underline in [
        ("Adi Shankara Institute of Engineering and Technology",14,True,False),
        ("Kalady, Ernakulam, Kerala, India",9,False,False),
        ("Department of Computer Science & Engineering",12,True,False),
        ("Project Topic Submission Form",14,True,True)
    ]:
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after=Pt(2)
        r=p.add_run(text); r.font.name="Times New Roman"; r.font.size=Pt(size); r.bold=bold; r.underline=underline

    t=doc.add_table(rows=3, cols=2); t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=False
    t.columns[0].width=Inches(1.45); t.columns[1].width=Inches(5.2)
    vals=[
        ("NAME OF THE\nTEAM MEMBERS",extras.get("team_members","")),
        ("ROLL NO",extras.get("roll_numbers","")),
        ("CLASS",extras.get("class_name","S7-CSE-C"))
    ]
    for i,(a,b) in enumerate(vals):
        cell_text(t.cell(i,0),a,True); cell_text(t.cell(i,1),b,i==2)
        t.rows[i].height=Inches(.6)
    set_borders(t)

    section(doc,"1. Title of Proposed Project Topic:",abstract.get("title",""))
    section(doc,"2. Relevance and Brief overview of Area of Project:",find_section(abstract,["relevance","brief overview","area of project"]))
    section(doc,"3. Overview of Literature currently available:",find_section(abstract,["overview of literature","literature"]))
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run("Link:"); r.bold=True
    if extras.get("literature_link"): doc.add_paragraph(extras["literature_link"])
    section(doc,"4. References:",find_section(abstract,["references","reference"]))

    doc.add_page_break()
    section(doc,"Official Purpose:")
    section(doc,"Recommendation and Comments by Guide:")
    doc.add_paragraph("\n\n")
    section(doc,"Name of Guide:")
    section(doc,"Signature of Guide:")
    section(doc,"Recommendation and Comments by Project Coordinators:")
    doc.add_paragraph("\n\n")
    if spec.get("keywords_required") and abstract.get("keywords"):
        p=doc.add_paragraph(); r=p.add_run("Keywords: "); r.bold=True
        p.add_run(", ".join(map(str,abstract["keywords"])))
    doc.save(path)

@app.get("/health")
def health():
    return {"status":"ok","service":"academic-abstract-document-service"}

@app.post("/generate/abstract-docx")
async def generate_docx(
    template: UploadFile=File(...),
    payload: str=Form(...),
    output_format: str=Form("docx")
):
    if not (template.filename or "").lower().endswith(".pdf"):
        raise HTTPException(415,"template must be a PDF")
    data=parse_obj(payload,"payload")
    abstract=data.get("abstract") or {}
    spec=data.get("template_spec") or {}
    if not isinstance(abstract,dict): raise HTTPException(400,"payload.abstract must be an object")
    if output_format not in ("docx","pdf"): raise HTTPException(400,"output_format must be docx or pdf")
    raw=await template.read()
    if not raw.startswith(b"%PDF"): raise HTTPException(400,"Uploaded template is not a valid PDF")
    with tempfile.TemporaryDirectory() as td:
        work=Path(td); (work/"source.pdf").write_bytes(raw)
        docx=work/"completed_abstract.docx"
        build_docx(abstract,spec,data,docx)
        result=docx
        media="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        if output_format=="pdf":
            lo=shutil.which("libreoffice") or shutil.which("soffice")
            if not lo: raise HTTPException(501,"PDF conversion requires LibreOffice in the deployment image. Request DOCX first.")
            run=subprocess.run([lo,"--headless","--convert-to","pdf","--outdir",td,str(docx)],capture_output=True,text=True,timeout=90)
            result=work/"completed_abstract.pdf"
            if run.returncode or not result.exists(): raise HTTPException(500,"PDF conversion failed: "+run.stderr[-1000:])
            media="application/pdf"
        # Copy outside TemporaryDirectory so FileResponse can stream it.
        import os
        fd, dest=tempfile.mkstemp(suffix=result.suffix,prefix="abstract_"); os.close(fd)
        shutil.copyfile(result,dest)
        return FileResponse(dest,media_type=media,filename=result.name)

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
            [
                lo, "--headless",
                "--convert-to", "pdf",
                "--outdir", td,
                str(source)
            ],
            capture_output=True,
            text=True,
            timeout=90
        )

        result = work / "input.pdf"

        if run.returncode != 0 or not result.exists():
            raise HTTPException(
                500, "PDF conversion failed: " + run.stderr[-1000:]
            )

        import os
        fd, dest = tempfile.mkstemp(suffix=".pdf", prefix="abstract_")
        os.close(fd)
        shutil.copyfile(result, dest)

        return FileResponse(
            dest,
            media_type="application/pdf",
            filename="completed_abstract.pdf"
        )

