import hmac
import io
import json
import os
import re
import time
import unicodedata
import urllib.parse
import uuid
from collections import defaultdict
from contextlib import asynccontextmanager
from pathlib import Path
import httpx
from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from openai import AsyncOpenAI
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from fpdf import FPDF

@asynccontextmanager
async def lifespan(app: FastAPI):
    async with httpx.AsyncClient(timeout=20.0, follow_redirects=False) as http_client:
        app.state.http_client = http_client
        yield

app = FastAPI(title="Multi-Agent AI Builder API", lifespan=lifespan)

DEFAULT_CORS_ORIGINS = [
    "https://multi-agent-ai-h08f.onrender.com",
    "http://127.0.0.1:8000",
    "http://localhost:8000",
]
_raw_cors = os.environ.get("CORS_ORIGINS", "").strip()
ALLOWED_ORIGINS = (
    [o.strip() for o in _raw_cors.split(",") if o.strip()]
    if _raw_cors
    else DEFAULT_CORS_ORIGINS
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type", "Authorization", "X-Access-Token"],
)

@app.middleware("http")
async def add_security_headers(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    return response

MAX_IMAGE_BYTES = 5 * 1024 * 1024
ALLOWED_IMAGE_HOSTS = frozenset({
    "commons.wikimedia.org",
    "upload.wikimedia.org",
    "image.pollinations.ai",
})
_PDF_CHAR_TRANSLATIONS = str.maketrans({
    "\u2014": "-",   # em dash
    "\u2013": "-",   # en dash
    "\u2019": "'",   # right single quote
    "\u2018": "'",   # left single quote
    "\u201c": '"',   # left double quote
    "\u201d": '"',   # right double quote
    "\u2022": "*",   # bullet
    "\u2026": "...", # ellipsis
    "\u20b9": "INR ", # rupee
    "\u20ac": "EUR ", # euro
    "\u00a3": "GBP ", # pound
    "\u00d7": "x",   # multiplication sign
    "\u2192": "->",  # right arrow
    "\u00a0": " ",   # non-breaking space
})
_UNICODE_FONT_REGULAR = Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf")
_UNICODE_FONT_BOLD = Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")
GENERATE_RATE_LIMIT_MAX = 10
GENERATE_RATE_LIMIT_WINDOW_SEC = 60
_generate_rate_buckets = defaultdict(list)

def _verify_access_token(x_access_token: str | None, authorization: str | None) -> None:
    expected = os.environ.get("ACCESS_TOKEN", "").strip()
    if not expected:
        raise HTTPException(status_code=503, detail="ACCESS_TOKEN is not configured")
    provided = (x_access_token or "").strip()
    if not provided and authorization:
        parts = authorization.strip().split(" ", 1)
        if len(parts) == 2 and parts[0].lower() == "bearer":
            provided = parts[1].strip()
    if not provided or not hmac.compare_digest(provided, expected):
        raise HTTPException(status_code=401, detail="Unauthorized")

def _check_generate_rate_limit(client_ip: str) -> bool:
    now = time.time()
    recent = [t for t in _generate_rate_buckets[client_ip] if now - t < GENERATE_RATE_LIMIT_WINDOW_SEC]
    if len(recent) >= GENERATE_RATE_LIMIT_MAX:
        _generate_rate_buckets[client_ip] = recent
        return False
    recent.append(now)
    _generate_rate_buckets[client_ip] = recent
    return True

def _cleanup_old_outputs(max_age_sec: int = 3600, max_files: int = 50) -> int:
    now = time.time()
    removed = 0
    remaining = []
    for entry in OUTPUT_DIR.iterdir():
        try:
            if not entry.is_file() or entry.is_symlink():
                continue
            mtime = entry.stat().st_mtime
            if now - mtime > max_age_sec:
                entry.unlink()
                removed += 1
            else:
                remaining.append((mtime, entry))
        except OSError:
            continue
    if len(remaining) > max_files:
        remaining.sort(key=lambda item: item[0])
        for _, entry in remaining[: len(remaining) - max_files]:
            try:
                entry.unlink()
                removed += 1
            except OSError:
                continue
    return removed

def _resolve_output_file(filename: str) -> Path:
    if not filename or filename != Path(filename).name or not re.fullmatch(r"[A-Za-z0-9._-]+", filename) or ".." in filename:
        raise HTTPException(status_code=400, detail="Invalid filename")
    base = OUTPUT_DIR.resolve()
    candidate = (OUTPUT_DIR / filename).resolve()
    if not candidate.is_relative_to(base):
        raise HTTPException(status_code=400, detail="Invalid file path")
    return candidate

def _download_media_type(file_path: Path) -> str | None:
    if file_path.suffix.lower() in (".html", ".htm", ".svg", ".xhtml"):
        return "application/octet-stream"
    return None

client = AsyncOpenAI(
    base_url="https://openrouter.ai/api/v1",
    api_key=os.environ.get("OPENROUTER_API_KEY", ""),
    timeout=40.0,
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

THEMES = {
    "dark_navy": {
        "name": "Dark Cyber Navy",
        "bg": (15, 23, 42), "card": (30, 41, 59), "accent": (56, 189, 248),
        "text": (248, 250, 252), "muted": (148, 163, 184),
        "hex_bg": "#0f172a", "hex_card": "#1e293b", "hex_accent": "#38bdf8", "hex_text": "#f8fafc",
    },
    "corporate_light": {
        "name": "Clean Corporate Light",
        "bg": (248, 250, 252), "card": (255, 255, 255), "accent": (37, 99, 235),
        "text": (15, 23, 42), "muted": (71, 85, 105),
        "hex_bg": "#f8fafc", "hex_card": "#ffffff", "hex_accent": "#2563eb", "hex_text": "#0f172a",
    },
    "emerald_nature": {
        "name": "Emerald Nature",
        "bg": (6, 44, 34), "card": (14, 65, 51), "accent": (52, 211, 153),
        "text": (236, 253, 245), "muted": (167, 243, 208),
        "hex_bg": "#062c22", "hex_card": "#0e4133", "hex_accent": "#34d399", "hex_text": "#ecfdf5",
    },
    "sunset_gold": {
        "name": "Royal Sunset Gold",
        "bg": (28, 18, 36), "card": (48, 30, 61), "accent": (251, 191, 36),
        "text": (254, 249, 195), "muted": (216, 180, 254),
        "hex_bg": "#1c1224", "hex_card": "#301e3d", "hex_accent": "#fbbf24", "hex_text": "#fef9c3",
    },
    "monochrome": {
        "name": "Minimal Monochrome",
        "bg": (24, 24, 27), "card": (39, 39, 42), "accent": (228, 228, 231),
        "text": (250, 250, 250), "muted": (161, 161, 170),
        "hex_bg": "#18181b", "hex_card": "#27272a", "hex_accent": "#e4e4e7", "hex_text": "#fafafa",
    },
}

class BuildRequest(BaseModel):
    prompt: str
    theme: str = "auto"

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

def _is_allowed_image_url(url: str) -> bool:
    try:
        parsed = urllib.parse.urlsplit(url)
    except ValueError:
        return False
    if parsed.scheme.lower() != "https":
        return False
    if parsed.username or parsed.password:
        return False
    return (parsed.hostname or "").lower() in ALLOWED_IMAGE_HOSTS

def _sanitize_pdf_text(text: str) -> str:
    cleaned = str(text or "").translate(_PDF_CHAR_TRANSLATIONS)
    normalized = unicodedata.normalize("NFKD", cleaned)
    return normalized.encode("latin-1", "ignore").decode("latin-1")

async def fetch_real_photo_url(query: str, http_client: httpx.AsyncClient | None = None) -> str | None:
    try:
        q = urllib.parse.quote(query)
        api_url = (
            "https://commons.wikimedia.org/w/api.php?action=query&generator=search"
            f"&gsrsearch=filetype:bitmap+{q}&gsrnamespace=6&gsrlimit=3"
            "&prop=imageinfo&iiprop=url&iiurlwidth=1024&format=json"
        )
        headers = {"User-Agent": "MultiAgentAIBuilder/1.0"}
        if http_client is not None:
            resp = await http_client.get(api_url, headers=headers, timeout=8.0)
        else:
            async with httpx.AsyncClient(timeout=20.0, follow_redirects=False) as tmp_client:
                resp = await tmp_client.get(api_url, headers=headers, timeout=8.0)
        if resp.status_code != 200:
            return None
        data = resp.json()
        pages = data.get("query", {}).get("pages", {})
        for page in pages.values():
            info = page.get("imageinfo", [{}])[0]
            thumb = info.get("thumburl") or info.get("url")
            if (
                thumb
                and _is_allowed_image_url(thumb)
                and urllib.parse.urlsplit(thumb).path.lower().endswith((".jpg", ".jpeg", ".png"))
            ):
                return thumb
    except Exception:
        pass
    return None

def make_ai_image_url(prompt: str, width: int = 1024, height: int = 640) -> str:
    encoded = urllib.parse.quote(prompt)
    return f"https://image.pollinations.ai/prompt/{encoded}?width={width}&height={height}&model=flux&nologo=true"

async def resolve_visual(
    visual_type: str,
    visual_query: str,
    width: int = 1024,
    height: int = 640,
    http_client: httpx.AsyncClient | None = None,
) -> tuple[str, str]:
    if visual_type == "real_photo":
        real_url = await fetch_real_photo_url(visual_query, http_client=http_client)
        if real_url:
            return real_url, "Real Photo (Wikimedia Commons)"
        return make_ai_image_url(f"realistic DSLR photograph of {visual_query}, natural lighting, 8k", width, height), "Photorealistic FLUX (Fallback)"
    return make_ai_image_url(visual_query, width, height), "Pollinations FLUX AI"

async def _stream_image_bytes(client: httpx.AsyncClient, url: str, max_bytes: int) -> bytes | None:
    async with client.stream(
        "GET",
        url,
        headers={"User-Agent": "MultiAgentAIBuilder/1.0"},
        timeout=18.0,
    ) as resp:
        if resp.status_code != 200:
            return None
        content_length = resp.headers.get("Content-Length")
        if content_length:
            try:
                if int(content_length) > max_bytes:
                    return None
            except ValueError:
                return None
        chunks = []
        total = 0
        async for chunk in resp.aiter_bytes():
            if not chunk:
                continue
            total += len(chunk)
            if total > max_bytes:
                return None
            chunks.append(chunk)
        data = b"".join(chunks)
        return data if len(data) > 1000 else None

async def download_image_bytes(
    url: str,
    max_bytes: int = MAX_IMAGE_BYTES,
    http_client: httpx.AsyncClient | None = None,
) -> bytes | None:
    if not _is_allowed_image_url(url):
        return None
    try:
        if http_client is not None:
            return await _stream_image_bytes(http_client, url, max_bytes)
        async with httpx.AsyncClient(timeout=20.0, follow_redirects=False) as tmp_client:
            return await _stream_image_bytes(tmp_client, url, max_bytes)
    except Exception:
        pass
    return None

async def call_ai(model: str, messages: list[dict], json_mode: bool = False) -> tuple[str, str]:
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
                actual_model = getattr(res, "model", None) or m
                return content, actual_model
        except Exception as e:
            last_err = e
            continue
    raise HTTPException(status_code=502, detail=f"OpenRouter error: {last_err}")

def build_pptx(slide_data: dict, file_path: Path, theme_cfg: dict, img_bytes: bytes | None) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    BG = RGBColor(*theme_cfg["bg"])
    CARD = RGBColor(*theme_cfg["card"])
    ACCENT = RGBColor(*theme_cfg["accent"])
    TEXT = RGBColor(*theme_cfg["text"])
    MUTED = RGBColor(*theme_cfg["muted"])

    # Slide 1: Hero Title Slide
    s0 = prs.slides.add_slide(blank)
    s0.background.fill.solid()
    s0.background.fill.fore_color.rgb = BG
    bar0 = s0.shapes.add_shape(1, Inches(0.9), Inches(2.0), Inches(1.4), Inches(0.08))
    bar0.fill.solid()
    bar0.fill.fore_color.rgb = ACCENT
    bar0.line.fill.background()

    title_w = Inches(7.2) if img_bytes else Inches(11.5)
    tb = s0.shapes.add_textbox(Inches(0.9), Inches(2.3), title_w, Inches(3.5))
    tf = tb.text_frame
    tf.word_wrap = True
    p_title = tf.paragraphs[0]
    p_title.text = slide_data.get("title", "Presentation")
    p_title.font.size = Pt(38)
    p_title.font.bold = True
    p_title.font.color.rgb = TEXT

    p_sub = tf.add_paragraph()
    p_sub.text = slide_data.get("subtitle", "")
    p_sub.font.size = Pt(20)
    p_sub.font.color.rgb = MUTED
    p_sub.space_before = Pt(14)

    if img_bytes:
        try:
            s0.shapes.add_picture(io.BytesIO(img_bytes), Inches(8.4), Inches(1.5), width=Inches(4.2))
        except Exception:
            pass

    # Content Slides
    slides = [
        s for s in slide_data.get("slides", [])
        if "title slide" not in s.get("heading", "").lower()
    ]
    for slide_info in slides:
        s = prs.slides.add_slide(blank)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = BG

        top_bar = s.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = ACCENT
        top_bar.line.fill.background()

        hdr = s.shapes.add_textbox(Inches(0.8), Inches(0.55), Inches(11.7), Inches(0.9))
        htf = hdr.text_frame
        htf.word_wrap = True
        hp = htf.paragraphs[0]
        hp.text = slide_info.get("heading", "")
        hp.font.size = Pt(28)
        hp.font.bold = True
        hp.font.color.rgb = ACCENT

        card = s.shapes.add_shape(1, Inches(0.8), Inches(1.65), Inches(11.7), Inches(5.1))
        card.fill.solid()
        card.fill.fore_color.rgb = CARD
        card.line.fill.background()

        btb = s.shapes.add_textbox(Inches(1.1), Inches(1.95), Inches(11.1), Inches(4.5))
        btf = btb.text_frame
        btf.word_wrap = True
        for b_idx, bullet in enumerate(slide_info.get("bullets", [])):
            bp = btf.paragraphs[0] if b_idx == 0 else btf.add_paragraph()
            bp.text = f"•  {bullet}"
            bp.font.size = Pt(19)
            bp.font.color.rgb = TEXT
            bp.space_after = Pt(14)

    prs.save(str(file_path))

def build_pdf(doc_data: dict, file_path: Path, theme_cfg: dict, img_bytes: bytes | None) -> None:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=16)
    pdf.add_page()

    use_unicode_font = False
    font_family = "Helvetica"
    bold_style = "B"
    if _UNICODE_FONT_REGULAR.is_file():
        try:
            pdf.add_font("DejaVu", "", str(_UNICODE_FONT_REGULAR))
            if _UNICODE_FONT_BOLD.is_file():
                pdf.add_font("DejaVu", "B", str(_UNICODE_FONT_BOLD))
            else:
                bold_style = ""
            font_family = "DejaVu"
            use_unicode_font = True
        except Exception:
            font_family = "Helvetica"
            bold_style = "B"

    def _fmt(text: str) -> str:
        return str(text or "") if use_unicode_font else _sanitize_pdf_text(text)

    # Header banner styled with chosen theme
    pdf.set_fill_color(*theme_cfg["bg"])
    pdf.rect(0, 0, 210, 38, "F")
    pdf.set_fill_color(*theme_cfg["accent"])
    pdf.rect(0, 38, 210, 2, "F")

    pdf.set_xy(14, 11)
    pdf.set_text_color(*theme_cfg["text"])
    pdf.set_font(font_family, bold_style, 18)
    pdf.multi_cell(182, 9, _fmt(doc_data.get("title", "Document")))
    pdf.set_y(46)

    if img_bytes:
        tmp_img = OUTPUT_DIR / f"tmp_{uuid.uuid4().hex[:8]}.jpg"
        try:
            tmp_img.write_bytes(img_bytes)
            pdf.image(str(tmp_img), x=14, w=182)
            pdf.ln(6)
        except Exception:
            pass
        finally:
            if tmp_img.exists():
                tmp_img.unlink()

    for sec in doc_data.get("sections", []):
        pdf.set_x(14)
        pdf.set_text_color(*theme_cfg["accent"] if sum(theme_cfg["accent"]) < 500 else (30, 64, 175))
        pdf.set_font(font_family, bold_style, 13)
        pdf.multi_cell(182, 8, _fmt(sec.get("heading", "")))
        pdf.set_x(14)
        pdf.set_text_color(30, 41, 59)
        pdf.set_font(font_family, "", 11)
        pdf.multi_cell(182, 6, _fmt(sec.get("body", "")))
        pdf.ln(4)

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
    file_path = _resolve_output_file(filename)
    if not file_path.is_file():
        raise HTTPException(status_code=404, detail="File expired or not found")
    safe_name = file_path.name
    kwargs = {
        "path": file_path,
        "filename": safe_name,
        "headers": {
            "Content-Disposition": f'attachment; filename="{safe_name}"',
            "X-Content-Type-Options": "nosniff",
        },
    }
    media_type = _download_media_type(file_path)
    if media_type:
        kwargs["media_type"] = media_type
    return FileResponse(**kwargs)

@app.post("/generate")
async def generate(req: BuildRequest, request: Request):
    _verify_access_token(
        request.headers.get("X-Access-Token"),
        request.headers.get("Authorization"),
    )
    client_ip = request.client.host if request.client else "unknown"
    if not _check_generate_rate_limit(client_ip):
        raise HTTPException(status_code=429, detail="Rate limit exceeded. Try again shortly.")
    _cleanup_old_outputs(max_age_sec=3600, max_files=50)
    if not req.prompt.strip():
        raise HTTPException(status_code=400, detail="Prompt cannot be empty")
    if not os.environ.get("OPENROUTER_API_KEY"):
        raise HTTPException(status_code=500, detail="OPENROUTER_API_KEY is missing in Render")

    try:
        router_sys = (
            "You are Nemotron 3 Ultra, the master AI router. Analyze the user's prompt and decide:\n"
            "1. 'type': 'website' (web pages/apps), 'ppt' (presentations), 'pdf' (reports/proposals/resumes), "
            "'animation' (pure animated interactive HTML5 canvas/CSS/SVG scene), or 'image' (standalone photo/picture).\n"
            "2. 'visual_type': 'real_photo' if real-world photography fits best (nature, people, cities, gadgets, solar farms, medicine), "
            "or 'ai_art' for illustrations, 3D renders, logos, or sci-fi/creative art.\n"
            "3. 'visual_query': concise 3-6 word search/generation query for the hero image.\n"
            "4. 'auto_theme': one of 'dark_navy', 'corporate_light', 'emerald_nature', 'sunset_gold', 'monochrome'.\n"
            "5. 'use_animation': true or false.\n"
            "6. 'instruction': detailed build prompt.\n"
            "Return ONLY valid JSON with keys: type, visual_type, visual_query, auto_theme, use_animation, instruction."
        )
        plan_raw, orch_model = await call_ai(
            MODELS["orchestrator"],
            [{"role": "system", "content": router_sys}, {"role": "user", "content": req.prompt}],
            json_mode=True,
        )
        plan = extract_json(plan_raw)
        task_type = plan.get("type", "website")
        visual_type = plan.get("visual_type", "ai_art")
        visual_query = plan.get("visual_query", req.prompt[:60])
        use_animation = bool(plan.get("use_animation", True))
        instruction = plan.get("instruction", req.prompt)

        chosen_theme_key = req.theme if req.theme in THEMES else plan.get("auto_theme", "dark_navy")
        if chosen_theme_key not in THEMES:
            chosen_theme_key = "dark_navy"
        theme_cfg = THEMES[chosen_theme_key]
        file_id = uuid.uuid4().hex[:10]
        http_client = getattr(request.app.state, "http_client", None)

        # Standalone Image / Real Photo Request
        if task_type == "image":
            img_url, visual_engine = await resolve_visual(visual_type, visual_query, 1024, 1024, http_client=http_client)
            return {
                "task_type": "image",
                "image_url": img_url,
                "visual_type": visual_type,
                "theme_name": theme_cfg["name"],
                "models_used": {
                    "orchestrator": orch_model,
                    "builder": "Direct Visual Pipeline",
                    "visuals": visual_engine,
                },
            }

        # Website or Interactive Animation Request
        if task_type in ("website", "animation"):
            hero_url, visual_engine = await resolve_visual(visual_type, visual_query, 1200, 675, http_client=http_client)
            anim_note = (
                "Include smooth CSS @keyframes entrance animations, floating/pulse effects, hover transitions, and interactive JS motion."
                if (use_animation or task_type == "animation")
                else "Keep layout clean and responsive."
            )
            sys_prompt = (
                f"Return a complete, single-file responsive HTML document with embedded CSS and JS. "
                f"Use this exact color palette: background {theme_cfg['hex_bg']}, cards {theme_cfg['hex_card']}, "
                f"accent {theme_cfg['hex_accent']}, text {theme_cfg['hex_text']}. "
                f"Embed this hero visual URL inside an <img> tag with object-fit:cover: {hero_url} . "
                f"{anim_note} Output ONLY raw HTML with no markdown fences."
            )
            html_raw, builder_model = await call_ai(
                MODELS["website"],
                [{"role": "system", "content": sys_prompt}, {"role": "user", "content": instruction}],
            )
            html_code = strip_fences(html_raw)
            filename = f"app_{file_id}.html"
            (OUTPUT_DIR / filename).write_text(html_code, encoding="utf-8")
            return {
                "task_type": "website",
                "html": html_code,
                "download_url": f"/download/{filename}",
                "theme_name": theme_cfg["name"],
                "models_used": {
                    "orchestrator": orch_model,
                    "builder": builder_model,
                    "visuals": visual_engine,
                },
            }

        # PPT Presentation Request (with auto-embedded real photo or AI art)
        if task_type == "ppt":
            img_url, visual_engine = await resolve_visual(visual_type, visual_query, 960, 720, http_client=http_client)
            img_bytes = await download_image_bytes(img_url, http_client=http_client)
            ppt_raw, builder_model = await call_ai(
                MODELS["ppt_pdf"],
                [
                    {
                        "role": "system",
                        "content": (
                            "Generate presentation content as ONLY valid JSON (do NOT include a Title Slide inside slides[] and never use [Your Name] placeholders): "
                            "{\"title\": \"...\", \"subtitle\": \"...\", \"slides\": [{\"heading\": \"...\", \"bullets\": [\"...\"]}]}"
                        ),
                    },
                    {"role": "user", "content": instruction},
                ],
                json_mode=True,
            )
            slide_data = extract_json(ppt_raw)
            filename = f"deck_{file_id}.pptx"
            build_pptx(slide_data, OUTPUT_DIR / filename, theme_cfg, img_bytes)
            return {
                "task_type": "ppt",
                "slides": slide_data,
                "preview_image": img_url,
                "download_url": f"/download/{filename}",
                "theme_name": theme_cfg["name"],
                "models_used": {
                    "orchestrator": orch_model,
                    "builder": builder_model,
                    "visuals": visual_engine,
                },
            }

        # PDF Document Request (with auto-embedded real photo or AI art)
        img_url, visual_engine = await resolve_visual(visual_type, visual_query, 1024, 512, http_client=http_client)
        img_bytes = await download_image_bytes(img_url, http_client=http_client)
        pdf_raw, builder_model = await call_ai(
            MODELS["ppt_pdf"],
            [
                {
                    "role": "system",
                    "content": "Generate document content as ONLY valid JSON: {\"title\": \"...\", \"sections\": [{\"heading\": \"...\", \"body\": \"...\"}]}",
                },
                {"role": "user", "content": instruction},
            ],
            json_mode=True,
        )
        doc_data = extract_json(pdf_raw)
        filename = f"doc_{file_id}.pdf"
        build_pdf(doc_data, OUTPUT_DIR / filename, theme_cfg, img_bytes)
        return {
            "task_type": "pdf",
            "preview_image": img_url,
            "download_url": f"/download/{filename}",
            "theme_name": theme_cfg["name"],
            "models_used": {
                "orchestrator": orch_model,
                "builder": builder_model,
                "visuals": visual_engine,
            },
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
