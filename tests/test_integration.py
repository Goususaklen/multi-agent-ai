import asyncio
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

CI_NO_STUBS = os.environ.get("CI_NO_STUBS") == "1"

try:
    import httpx
    from fastapi.testclient import TestClient
    import fpdf  # noqa: F401
    import main as app_main
    _DEPS_AVAILABLE = True
    _IMPORT_ERR = None
except ImportError as exc:
    if CI_NO_STUBS:
        raise
    _DEPS_AVAILABLE = False
    _IMPORT_ERR = exc


@unittest.skipUnless(_DEPS_AVAILABLE, f"Real dependencies unavailable locally: {_IMPORT_ERR}")
class TestMultiAgentAIIntegration(unittest.TestCase):
    def setUp(self):
        app_main._generate_rate_buckets.clear()

    def test_health_and_security_headers(self):
        with TestClient(app_main.app) as client:
            resp = client.get("/health")
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.json()["status"], "online")
        self.assertEqual(resp.headers.get("x-content-type-options"), "nosniff")
        self.assertEqual(resp.headers.get("x-frame-options"), "DENY")
        self.assertEqual(resp.headers.get("referrer-policy"), "strict-origin-when-cross-origin")

    def test_generate_auth_enforcement(self):
        with mock.patch.dict(os.environ, {}, clear=True), TestClient(app_main.app) as client:
            r_unset = client.post("/generate", json={"prompt": "test"})
        self.assertEqual(r_unset.status_code, 503)

        with mock.patch.dict(os.environ, {"ACCESS_TOKEN": "top-secret-token-123"}, clear=True), \
             TestClient(app_main.app) as client:
            r_missing = client.post("/generate", json={"prompt": "test"})
            r_wrong = client.post(
                "/generate",
                json={"prompt": "test"},
                headers={"X-Access-Token": "wrong"},
            )
        self.assertEqual(r_missing.status_code, 401)
        self.assertEqual(r_wrong.status_code, 401)

    def test_download_headers_and_traversal_blocked(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            (tmp_dir / "test.html").write_text("<h1>hi</h1>", encoding="utf-8")
            with mock.patch.object(app_main, "OUTPUT_DIR", tmp_dir), TestClient(app_main.app) as client:
                r_ok = client.get("/download/test.html")
                r_bad = client.get("/download/..%2Fmain.py")
        self.assertEqual(r_ok.status_code, 200)
        self.assertTrue(r_ok.headers.get("content-type", "").startswith("application/octet-stream"))
        self.assertIn("attachment", r_ok.headers.get("content-disposition", ""))
        self.assertEqual(r_ok.headers.get("x-content-type-options"), "nosniff")
        self.assertIn(r_bad.status_code, (400, 404))

    def test_build_pdf_unicode_produces_valid_pdf(self):
        doc = {
            "title": "EV Report — ₹600 • “Smart” Test",
            "sections": [
                {
                    "heading": "Highlights – €50 £20 × 2 → OK…",
                    "body": "It’s ‘clean’\u00a0text with symbols — ₹1,200 total.",
                }
            ],
        }
        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = Path(tmp) / "report.pdf"
            app_main.build_pdf(doc, pdf_path, app_main.THEMES["dark_navy"], None)
            data = pdf_path.read_bytes()
            self.assertTrue(data.startswith(b"%PDF-"))
            self.assertGreater(len(data), 500)

            fallback_path = Path(tmp) / "fallback.pdf"
            with mock.patch.object(app_main, "_UNICODE_FONT_REGULAR", Path(tmp) / "nonexistent.ttf"):
                app_main.build_pdf(doc, fallback_path, app_main.THEMES["corporate_light"], None)
            fb_data = fallback_path.read_bytes()
            self.assertTrue(fb_data.startswith(b"%PDF-"))
            self.assertGreater(len(fb_data), 500)

    def test_download_image_bytes_ssrf_and_size_limit(self):
        oversized = b"z" * (app_main.MAX_IMAGE_BYTES + 1024)
        valid_img = b"v" * 2048

        def handler(request: httpx.Request) -> httpx.Response:
            if "oversized" in str(request.url):
                return httpx.Response(200, content=oversized)
            return httpx.Response(200, content=valid_img)

        async def _run():
            async with httpx.AsyncClient(transport=httpx.MockTransport(handler)) as client:
                self.assertIsNone(
                    await app_main.download_image_bytes("https://evil.example/img.jpg", http_client=client)
                )
                self.assertIsNone(
                    await app_main.download_image_bytes("http://upload.wikimedia.org/img.jpg", http_client=client)
                )
                self.assertIsNone(
                    await app_main.download_image_bytes(
                        "https://upload.wikimedia.org/oversized.jpg",
                        http_client=client,
                    )
                )
                self.assertEqual(
                    await app_main.download_image_bytes(
                        "https://upload.wikimedia.org/good.jpg",
                        http_client=client,
                    ),
                    valid_img,
                )

        asyncio.run(_run())


if __name__ == "__main__":
    unittest.main()
