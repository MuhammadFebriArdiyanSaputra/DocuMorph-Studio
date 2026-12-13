import asyncio
import io
import sys
from pathlib import Path

import httpx
import img2pdf
import numpy as np
import pytest
from PIL import Image
from pypdf import PdfWriter
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

# Pastikan direktori backend masuk sys.path
BACKEND_DIR = Path(__file__).resolve().parent.parent
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))

import main  # noqa: E402
import security  # noqa: E402
import utils  # noqa: E402


class SyncASGITestClient:
    """
    Wrapper sinkron ringan di atas httpx.AsyncClient + ASGITransport.
    Menghindari isu kompatibilitas Starlette TestClient dengan httpx>=0.28.
    """

    def __init__(self, app):
        self.app = app

    def request(self, method: str, url: str, **kwargs) -> httpx.Response:
        async def _send():
            transport = httpx.ASGITransport(app=self.app)
            async with httpx.AsyncClient(
                transport=transport, base_url="http://testserver"
            ) as async_client:
                return await async_client.request(method, url, **kwargs)

        return asyncio.run(_send())

    def get(self, url: str, **kwargs) -> httpx.Response:
        return self.request("GET", url, **kwargs)

    def post(self, url: str, **kwargs) -> httpx.Response:
        return self.request("POST", url, **kwargs)


@pytest.fixture(autouse=True)
def isolated_storage(tmp_path, monkeypatch):
    """
    Mengisolasi UPLOAD_DIR, OUTPUT_DIR, dan PROJECT_ROOT ke direktori sementara
    serta mereset bucket rate-limiter untuk setiap tes.
    """
    upload_dir = tmp_path / "uploads"
    output_dir = tmp_path / "outputs"
    upload_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    monkeypatch.setattr(main, "UPLOAD_DIR", str(upload_dir))
    monkeypatch.setattr(main, "OUTPUT_DIR", str(output_dir))
    monkeypatch.setattr(utils, "UPLOAD_DIR", str(upload_dir))
    monkeypatch.setattr(utils, "OUTPUT_DIR", str(output_dir))
    monkeypatch.setattr(utils, "PROJECT_ROOT", str(tmp_path))

    security.RateLimitMiddleware.reset_all()

    return {"uploads": upload_dir, "outputs": output_dir}


@pytest.fixture
def client(isolated_storage):
    return SyncASGITestClient(main.app)


def make_pdf_bytes(num_pages: int = 1) -> bytes:
    """Membuat file PDF valid dengan jumlah halaman tertentu di memori."""
    writer = PdfWriter()
    for _ in range(num_pages):
        writer.add_blank_page(width=595, height=842)
    buf = io.BytesIO()
    writer.write(buf)
    return buf.getvalue()


def make_pdf_with_text(page_texts: list[str]) -> bytes:
    """Membuat file PDF dengan teks unik di setiap halaman untuk menguji urutan & isi."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    for text in page_texts:
        c.setFont("Helvetica", 14)
        c.drawString(72, 750, text)
        c.showPage()
    c.save()
    return buf.getvalue()


def make_pdf_with_image(seed: int = 1, size=(1200, 900)) -> bytes:
    """Membuat PDF berisi gambar raster bertekstur untuk menguji kompresi PDF."""
    rng = np.random.default_rng(seed)
    arr = rng.integers(0, 256, (size[1], size[0], 3), dtype=np.uint8)
    img = Image.fromarray(arr)
    img_buf = io.BytesIO()
    img.save(img_buf, format="JPEG", quality=95)
    return img2pdf.convert(img_buf.getvalue())


def make_image_bytes(fmt: str = "PNG", size=(200, 280), color=(240, 240, 240)) -> bytes:
    """Membuat file gambar valid (PNG/JPEG) di memori."""
    img = Image.new("RGB", size, color=color)
    buf = io.BytesIO()
    img.save(buf, format=fmt)
    return buf.getvalue()


def make_noise_image_bytes(fmt: str = "JPEG", size=(900, 900), seed: int = 42, quality: int = 95) -> bytes:
    """Membuat gambar bertekstur/noise sehingga kompresi benar-benar mengurangi ukuran."""
    rng = np.random.default_rng(seed)
    arr = rng.integers(0, 256, (size[1], size[0], 3), dtype=np.uint8)
    img = Image.fromarray(arr)
    buf = io.BytesIO()
    if fmt.upper() in ("JPG", "JPEG"):
        img.save(buf, format="JPEG", quality=quality)
    else:
        img.save(buf, format=fmt)
    return buf.getvalue()
