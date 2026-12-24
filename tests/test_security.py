import asyncio
import io
import os
import re
import sys
import tempfile
import time
import types
import unittest
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))


def _install_stubs():
    if "fastapi" not in sys.modules:
        fastapi = types.ModuleType("fastapi")

        class HTTPException(Exception):
            def __init__(self, status_code: int, detail: str = ""):
                super().__init__(detail)
                self.status_code = status_code
                self.detail = detail

        class FastAPI:
            def __init__(self, *args, **kwargs):
                self.middlewares = []
                self.routes = []

            def add_middleware(self, *args, **kwargs):
                self.middlewares.append((args, kwargs))

            def middleware(self, kind):
                def dec(fn):
                    self.middlewares.append((kind, fn))
                    return fn
                return dec

            def get(self, path, **kwargs):
                def dec(fn):
                    self.routes.append(("GET", path, fn))
                    return fn
                return dec

            def post(self, path, **kwargs):
                def dec(fn):
                    self.routes.append(("POST", path, fn))
                    return fn
                return dec

        class Request:
            pass

        fastapi.FastAPI = FastAPI
        fastapi.HTTPException = HTTPException
        fastapi.Request = Request
        sys.modules["fastapi"] = fastapi

        cors = types.ModuleType("fastapi.middleware.cors")
        cors.CORSMiddleware = object
        sys.modules["fastapi.middleware"] = types.ModuleType("fastapi.middleware")
        sys.modules["fastapi.middleware.cors"] = cors

        responses = types.ModuleType("fastapi.responses")

        class FileResponse:
            def __init__(self, path, filename=None, headers=None, media_type=None):
                self.path = path
                self.filename = filename
                self.headers = headers or {}
                self.media_type = media_type

        class HTMLResponse:
            def __init__(self, content="", status_code=200):
                self.content = content
                self.status_code = status_code

        responses.FileResponse = FileResponse
        responses.HTMLResponse = HTMLResponse
        sys.modules["fastapi.responses"] = responses

    if "openai" not in sys.modules:
        openai = types.ModuleType("openai")

        class AsyncOpenAI:
            def __init__(self, *args, **kwargs):
                pass

        openai.AsyncOpenAI = AsyncOpenAI
        sys.modules["openai"] = openai

    if "pptx" not in sys.modules:
        pptx = types.ModuleType("pptx")
        pptx.Presentation = object
        sys.modules["pptx"] = pptx
        util = types.ModuleType("pptx.util")
        util.Inches = lambda x: x
        util.Pt = lambda x: x
        sys.modules["pptx.util"] = util
        dml = types.ModuleType("pptx.dml")
        color = types.ModuleType("pptx.dml.color")
        color.RGBColor = lambda *a: a
        sys.modules["pptx.dml"] = dml
        sys.modules["pptx.dml.color"] = color

    if "httpx" not in sys.modules:
        httpx = types.ModuleType("httpx")

        class Response:
            def __init__(self, status_code=200, headers=None, content=b"", chunks=None):
                self.status_code = status_code
                self.headers = headers or {}
                self._chunks = chunks if chunks is not None else [content]

            async def aiter_bytes(self):
                for chunk in self._chunks:
                    yield chunk

            async def __aenter__(self):
                return self

            async def __aexit__(self, *args):
                return False

        class Request:
            def __init__(self, method, url, headers=None):
                self.method = method
                self.url = url
                self.headers = headers or {}

        class MockTransport:
            def __init__(self, handler):
                self.handler = handler

        class AsyncClient:
            def __init__(self, transport=None, **kwargs):
                self.transport = transport

            def stream(self, method, url, headers=None, timeout=None):
                return self.transport.handler(Request(method, url, headers=headers))

            async def get(self, url, headers=None, timeout=None):
                return self.transport.handler(Request("GET", url, headers=headers))

            async def __aenter__(self):
                return self

            async def __aexit__(self, *args):
                return False

        httpx.Response = Response
        httpx.Request = Request
        httpx.MockTransport = MockTransport
        httpx.AsyncClient = AsyncClient
        sys.modules["httpx"] = httpx

    if "fpdf" not in sys.modules:
        fpdf = types.ModuleType("fpdf")
        fpdf.FPDF = object
        sys.modules["fpdf"] = fpdf


if os.environ.get("CI_NO_STUBS") != "1":
    _install_stubs()
import httpx
from fastapi import HTTPException
with mock.patch.object(Path, "mkdir", return_value=None):
    import main as app_main


class TestMultiAgentAISecurity(unittest.TestCase):
    def test_index_html_sandbox_and_no_slide_innerhtml(self):
        html = (REPO_ROOT / "index.html").read_text(encoding="utf-8")
        self.assertIn('iframe.setAttribute("sandbox", "allow-scripts")', html)
        self.assertNotIn("allow-same-origin", html)
        self.assertNotRegex(html, re.compile(r'div\.innerHTML\s*=\s*`<h3>Slide'))
        self.assertIn("h3.textContent =", html)
        self.assertIn("li.textContent = b", html)
        self.assertIn('id="accessToken"', html)
        self.assertIn("sessionStorage", html)
        self.assertNotIn("localStorage", html)
        self.assertIn("X-Access-Token", html)

    def test_sanitize_pdf_text_and_allowed_image_hosts(self):
        raw = "EV Report — ₹600 • “Smart” Test’s ‘plan’ – €50 £20 × 2 → ok…\u00a0end"
        cleaned = app_main._sanitize_pdf_text(raw)
        self.assertEqual(cleaned, "EV Report - INR 600 * \"Smart\" Test's 'plan' - EUR 50 GBP 20 x 2 -> ok... end")
        self.assertTrue(app_main._is_allowed_image_url("https://upload.wikimedia.org/wikipedia/commons/a.jpg"))
        self.assertTrue(app_main._is_allowed_image_url("https://commons.wikimedia.org/w/api.php"))
        self.assertTrue(app_main._is_allowed_image_url("https://image.pollinations.ai/prompt/cat"))
        self.assertFalse(app_main._is_allowed_image_url("http://upload.wikimedia.org/a.jpg"))
        self.assertFalse(app_main._is_allowed_image_url("https://evil.example/a.jpg"))
        self.assertFalse(app_main._is_allowed_image_url("https://user:pass@upload.wikimedia.org/a.jpg"))

    def test_auth_helper_fails_closed_and_validates_token(self):
        with mock.patch.dict(os.environ, {}, clear=True):
            with self.assertRaises(HTTPException) as ctx:
                app_main._verify_access_token("anything", None)
            self.assertEqual(ctx.exception.status_code, 503)

        with mock.patch.dict(os.environ, {"ACCESS_TOKEN": "super-secret-token-xyz"}, clear=True):
            with self.assertRaises(HTTPException) as ctx:
                app_main._verify_access_token(None, None)
            self.assertEqual(ctx.exception.status_code, 401)

            with self.assertRaises(HTTPException) as ctx:
                app_main._verify_access_token("wrong", None)
            self.assertEqual(ctx.exception.status_code, 401)

            app_main._verify_access_token("super-secret-token-xyz", None)
            app_main._verify_access_token(None, "Bearer super-secret-token-xyz")

    def test_cleanup_old_outputs_removes_expired_and_enforces_max_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            now = time.time()

            old_file = tmp_dir / "old.html"
            old_file.write_text("old", encoding="utf-8")
            os.utime(old_file, (now - 4000, now - 4000))

            recent_files = []
            for i in range(4):
                f = tmp_dir / f"new_{i}.html"
                f.write_text(str(i), encoding="utf-8")
                os.utime(f, (now - (100 - i * 10), now - (100 - i * 10)))
                recent_files.append(f)

            with mock.patch.object(app_main, "OUTPUT_DIR", tmp_dir):
                removed = app_main._cleanup_old_outputs(max_age_sec=3600, max_files=2)

            self.assertEqual(removed, 3)
            self.assertFalse(old_file.exists())
            self.assertFalse(recent_files[0].exists())
            self.assertFalse(recent_files[1].exists())
            self.assertTrue(recent_files[2].exists())
            self.assertTrue(recent_files[3].exists())

    def test_html_download_mime_and_disposition(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            html_file = tmp_dir / "app_123.html"
            html_file.write_text("<script>alert(1)</script>", encoding="utf-8")
            with mock.patch.object(app_main, "OUTPUT_DIR", tmp_dir):
                resp = app_main.download_file("app_123.html")
            self.assertEqual(resp.media_type, "application/octet-stream")
            self.assertEqual(resp.headers.get("Content-Disposition"), 'attachment; filename="app_123.html"')
            self.assertEqual(resp.headers.get("X-Content-Type-Options"), "nosniff")

    def test_path_traversal_and_symlink_escape_blocked(self):
        with tempfile.TemporaryDirectory() as tmp, tempfile.TemporaryDirectory() as outside:
            tmp_dir = Path(tmp)
            secret_file = Path(outside) / "secret.txt"
            secret_file.write_text("nope", encoding="utf-8")
            escape_link = tmp_dir / "escape.txt"
            escape_link.symlink_to(secret_file)

            with mock.patch.object(app_main, "OUTPUT_DIR", tmp_dir):
                for bad in ("../secret.txt", "..\\secret.txt", "sub/file.txt", "escape.txt"):
                    with self.assertRaises(HTTPException) as ctx:
                        app_main._resolve_output_file(bad)
                    self.assertEqual(ctx.exception.status_code, 400)

    def test_download_image_bytes_cap(self):
        oversized = b"a" * (app_main.MAX_IMAGE_BYTES + 1024)
        ok_bytes = b"x" * 2048

        def handler(request):
            url = str(request.url)
            if "big.jpg" in url:
                return httpx.Response(200, content=oversized)
            if "hdr-big.jpg" in url:
                return httpx.Response(
                    200,
                    headers={"Content-Length": str(app_main.MAX_IMAGE_BYTES + 1)},
                    content=b"small",
                )
            return httpx.Response(200, content=ok_bytes)

        async def _run():
            async with httpx.AsyncClient(transport=httpx.MockTransport(handler)) as client:
                self.assertIsNone(await app_main.download_image_bytes("https://evil.example/ok.jpg", http_client=client))
                self.assertIsNone(await app_main.download_image_bytes("https://upload.wikimedia.org/big.jpg", http_client=client))
                self.assertIsNone(await app_main.download_image_bytes("https://upload.wikimedia.org/hdr-big.jpg", http_client=client))
                self.assertEqual(
                    await app_main.download_image_bytes("https://upload.wikimedia.org/ok.jpg", http_client=client),
                    ok_bytes,
                )

        asyncio.run(_run())


if __name__ == "__main__":
    unittest.main()
