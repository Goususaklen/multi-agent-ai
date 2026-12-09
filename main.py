import json
import os
import re
import uuid
from pathlib import Path
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from openai import AsyncOpenAI
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.dml.color import RGBColor
from fpdf import FPDF

app = FastAPI(title="Multi-Agent AI Builder API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

client = AsyncOpenAI(
    base_url="https://openrouter.ai/api/v1",
    api_key=os.environ.get("OPENROUTER_API_KEY", ""),
    timeout=35.0,
)

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = Path("/tmp/generated_files")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
USE_FREE_MODELS = os.environ.get("USE_FREE_MODELS", "true").lower() == "true"

MODELS = {
    "orchestrator": "nvidia/nemotron-3-ultra-550b-a55b:free",
    "website": "nvidia/nemotron-3.5-super-vl:free" if USE_FREE_MODELS else "moonshotai/kimi-k3.1-pro",
    "ppt_pdf": "google/gemma-4-31b-it:free" if USE_FREE_MODELS else "deepseek/deepseek-v4.1-flash",
    "fallback": "openrouter/free",
}

class BuildRequest(BaseModel):
    prompt: str

def strip_fences(text: str) -> str:
    text = text.strip()
    if text.startswith("```"):
        lines = text.splitlines()[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        return "\n".join(lines).strip()
    return text

def extract_json(text: str) -> dict:
    cleaned = strip_fences(text)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", cleaned, re.DOTALL)
        if match:
            return json.loads(match.group(0))
        raise

async def call_ai(model: str, messages: list[dict], json_mode: bool = False) -> str:
    models_to_try = [model, MODELS["fallback"]] if USE_FREE_MODELS else [model]
    last_err = None
    for m in models_to_try:
        try:
            kwargs = {
                "model": m,
                "messages": messages,
                "extra_body": {"reasoning": {"enabled": False}},
            }
            if json_mode:
                kwargs["response_format"] = {"type": "json_object"}
            res = await client.chat.completions.create(**kwargs)
            content = res.choices[0].message.content
            if content and content.strip():
                return content
        except Exception as e:
            last_err = e
            continue
    raise HTTPException(status_code=502, detail=f"OpenRouter error: {last_err}")

def build_pptx(slide_data: dict, file_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    BG = RGBColor(15, 23, 42)
    CARD = RGBColor(30, 41, 59)
    ACCENT = RGBColor(56, 189, 248)
    WHITE = RGBColor(248, 250, 252)
    MUTED = RGBColor(148, 163, 184)

    # Slide 1: Hero Title Slide
    s0 = prs.slides.add_slide(blank)
    s0.background.fill.solid()
    s0.background.fill.fore_color.rgb = BG
    bar0 = s0.shapes.add_shape(1, Inches(0.9), Inches(2.2), Inches(1.2), Inches(0.08))
    bar0.fill.solid()
    bar0.fill.fore_color.rgb = ACCENT
    bar0.line.fill.background()

    tb = s0.shapes.add_textbox(Inches(0.9), Inches(2.5), Inches(11.5), Inches(3.2))
    tf = tb.text_frame
    tf.word_wrap = True
    p_title = tf.paragraphs[0]
    p_title.text = slide_data.get("title", "Presentation")
    p_title.font.size = Pt(42)
    p_title.font.bold = True
    p_title.font.color.rgb = WHITE

    p_sub = tf.add_paragraph()
    p_sub.text = slide_data.get("subtitle", "")
    p_sub.font.size = Pt(22)
    p_sub.font.color.rgb = MUTED
    p_sub.space_before = Pt(16)

    # Content Slides (skip any accidental duplicate title slide)
    slides = [
        s for s in slide_data.get("slides", [])
        if "title slide" not in s.get("heading", "").lower()
    ]
    for idx, slide_info in enumerate(slides, start=2):
        s = prs.slides.add_slide(blank)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = BG

        top_bar = s.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = ACCENT
        top_bar.line.fill.background()

        hdr = s.shapes.add_textbox(Inches(0.8), Inches(0.55), Inches(11.7), Inches(1.0))
        htf = hdr.text_frame
        htf.word_wrap = True
        hp = htf.paragraphs[0]
        hp.text = slide_info.get("heading", "")
        hp.font.size = Pt(30)
        hp.font.bold = True
        hp.font.color.rgb = ACCENT

        card = s.shapes.add_shape(1, Inches(0.8), Inches(1.7), Inches(11.7), Inches(5.0))
        card.fill.solid()
        card.fill.fore_color.rgb = CARD
        card.line.fill.background()

        btb = s.shapes.add_textbox(Inches(1.1), Inches(2.0), Inches(11.1), Inches(4.4))
        btf = btb.text_frame
        btf.word_wrap = True
        for b_idx, bullet in enumerate(slide_info.get("bullets", [])):
            bp = btf.paragraphs[0] if b_idx == 0 else btf.add_paragraph()
            bp.text = f"•  {bullet}"
            bp.font.size = Pt(20)
            bp.font.color.rgb = WHITE
            bp.space_after = Pt(14)

    prs.save(str(file_path))

def build_pdf(doc_data: dict, file_path: Path) -> None:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 18)
    pdf.multi_cell(0, 10, doc_data.get("title", "Document").encode("latin-1", "replace").decode("latin-1"))
    pdf.ln(4)
    for sec in doc_data.get("sections", []):
        pdf.set_font("Helvetica", "B", 13)
        pdf.multi_cell(0, 8, sec.get("heading", "").encode("latin-1", "replace").decode("latin-1"))
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 6, sec.get("body", "").encode("latin-1", "replace").decode("latin-1"))
        pdf.ln(3)
    pdf.output(str(file_path))

@app.get("/", response_class=HTMLResponse)
def home():
    html_file = BASE_DIR / "index.html"
    if not html_file.exists():
        return HTMLResponse("<h1>index.html missing</h1>", status_code=404)
    return HTMLResponse(html_file.read_text(encoding="utf-8"))

@app.get("/health")
def health():
    return {"status": "online", "free_mode": USE_FREE_MODELS}

@app.get("/download/{filename}")
def download_file(filename: str):
    safe_name = Path(filename).name
    file_path = OUTPUT_DIR / safe_name
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File expired or not found")
    return FileResponse(path=file_path, filename=safe_name)

@app.post("/generate")
async def generate(req: BuildRequest):
    if not req.prompt.strip():
        raise HTTPException(status_code=400, detail="Prompt cannot be empty")
    if not os.environ.get("OPENROUTER_API_KEY"):
        raise HTTPException(status_code=500, detail="OPENROUTER_API_KEY is missing in Render")

    try:
        plan_raw = await call_ai(
            MODELS["orchestrator"],
            [
                {"role": "system", "content": "Classify the request into 'website', 'ppt', or 'pdf' and write a clear instruction. Return ONLY valid JSON: {\"type\": \"website|ppt|pdf\", \"instruction\": \"...\"}"},
                {"role": "user", "content": req.prompt},
            ],
            json_mode=True,
        )
        plan = extract_json(plan_raw)
        task_type = plan.get("type", "website")
        instruction = plan.get("instruction", req.prompt)
        file_id = uuid.uuid4().hex[:10]

        if task_type == "website":
            html_raw = await call_ai(
                MODELS["website"],
                [
                    {"role": "system", "content": "Return a complete, single-file responsive HTML document with embedded CSS and JS. Output ONLY raw HTML with no markdown fences."},
                    {"role": "user", "content": instruction},
                ],
            )
            html_code = strip_fences(html_raw)
            filename = f"site_{file_id}.html"
            (OUTPUT_DIR / filename).write_text(html_code, encoding="utf-8")
            return {"task_type": "website", "html": html_code, "download_url": f"/download/{filename}"}

        if task_type == "ppt":
            ppt_raw = await call_ai(
                MODELS["ppt_pdf"],
                [
                    {"role": "system", "content": "Generate presentation content as ONLY valid JSON (do NOT include a Title Slide inside slides[] and never use [Your Name] placeholders): {\"title\": \"...\", \"subtitle\": \"...\", \"slides\": [{\"heading\": \"...\", \"bullets\": [\"...\"]}]}"},
                    {"role": "user", "content": instruction},
                ],
                json_mode=True,
            )
            slide_data = extract_json(ppt_raw)
            filename = f"deck_{file_id}.pptx"
            build_pptx(slide_data, OUTPUT_DIR / filename)
            return {"task_type": "ppt", "slides": slide_data, "download_url": f"/download/{filename}"}

        pdf_raw = await call_ai(
            MODELS["ppt_pdf"],
            [
                {"role": "system", "content": "Generate document content as ONLY valid JSON: {\"title\": \"...\", \"sections\": [{\"heading\": \"...\", \"body\": \"...\"}]}"},
                {"role": "user", "content": instruction},
            ],
            json_mode=True,
        )
        doc_data = extract_json(pdf_raw)
        filename = f"doc_{file_id}.pdf"
        build_pdf(doc_data, OUTPUT_DIR / filename)
        return {"task_type": "pdf", "download_url": f"/download/{filename}"}

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
