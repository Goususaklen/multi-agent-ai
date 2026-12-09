import json
import os
import uuid
from pathlib import Path
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from openai import AsyncOpenAI
from pptx import Presentation
from pptx.util import Inches, Pt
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
)

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = Path("/tmp/generated_files")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
USE_FREE_MODELS = os.environ.get("USE_FREE_MODELS", "true").lower() == "true"

MODELS = {
    "orchestrator": "nvidia/nemotron-3-ultra-550b-a55b:free",
    "website": "qwen/qwen3-coder:free" if USE_FREE_MODELS else "moonshotai/kimi-k3.1-pro",
    "ppt_pdf": "deepseek/deepseek-v4.1-flash:free" if USE_FREE_MODELS else "deepseek/deepseek-v4.1-flash",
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

def build_pptx(slide_data: dict, file_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = slide_data.get("title", "Presentation")
    if len(title_slide.placeholders) > 1:
        title_slide.placeholders[1].text = slide_data.get("subtitle", "")
    for slide_info in slide_data.get("slides", []):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = slide_info.get("heading", "")
        body = slide.placeholders[1].text_frame
        body.clear()
        for idx, bullet in enumerate(slide_info.get("bullets", [])):
            p = body.paragraphs[0] if idx == 0 else body.add_paragraph()
            p.text = str(bullet)
            p.font.size = Pt(20)
            p.space_after = Pt(12)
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
    plan_res = await client.chat.completions.create(
        model=MODELS["orchestrator"],
        messages=[
            {"role": "system", "content": "Classify the user request into 'website', 'ppt', or 'pdf' and write a detailed instruction. Return ONLY valid JSON: {\"type\": \"website|ppt|pdf\", \"instruction\": \"...\"}"},
            {"role": "user", "content": req.prompt},
        ],
        response_format={"type": "json_object"},
        extra_body={"chat_template_kwargs": {"enable_thinking": False}},
    )
    plan = json.loads(plan_res.choices[0].message.content)
    task_type = plan.get("type", "website")
    instruction = plan.get("instruction", req.prompt)
    file_id = uuid.uuid4().hex[:10]

    if task_type == "website":
        res = await client.chat.completions.create(
            model=MODELS["website"],
            messages=[
                {"role": "system", "content": "Return a complete, single-file responsive HTML document with embedded CSS and JS. Output ONLY raw HTML with no markdown fences."},
                {"role": "user", "content": instruction},
            ],
        )
        html_code = strip_fences(res.choices[0].message.content)
        filename = f"site_{file_id}.html"
        (OUTPUT_DIR / filename).write_text(html_code, encoding="utf-8")
        return {"task_type": "website", "html": html_code, "download_url": f"/download/{filename}"}

    if task_type == "ppt":
        res = await client.chat.completions.create(
            model=MODELS["ppt_pdf"],
            messages=[
                {"role": "system", "content": "Generate presentation content as ONLY valid JSON: {\"title\": \"...\", \"subtitle\": \"...\", \"slides\": [{\"heading\": \"...\", \"bullets\": [\"...\"]}]}"},
                {"role": "user", "content": instruction},
            ],
            response_format={"type": "json_object"},
        )
        slide_data = json.loads(res.choices[0].message.content)
        filename = f"deck_{file_id}.pptx"
        build_pptx(slide_data, OUTPUT_DIR / filename)
        return {"task_type": "ppt", "slides": slide_data, "download_url": f"/download/{filename}"}

    res = await client.chat.completions.create(
        model=MODELS["ppt_pdf"],
        messages=[
            {"role": "system", "content": "Generate document content as ONLY valid JSON: {\"title\": \"...\", \"sections\": [{\"heading\": \"...\", \"body\": \"...\"}]}"},
            {"role": "user", "content": instruction},
        ],
        response_format={"type": "json_object"},
    )
    doc_data = json.loads(res.choices[0].message.content)
    filename = f"doc_{file_id}.pdf"
    build_pdf(doc_data, OUTPUT_DIR / filename)
    return {"task_type": "pdf", "download_url": f"/download/{filename}"}
