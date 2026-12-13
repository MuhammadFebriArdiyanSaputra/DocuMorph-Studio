import io
import zipfile

from docx import Document
from PIL import Image
from pypdf import PdfReader

from tests import endpoints
from tests.conftest import make_image_bytes, make_pdf_bytes


def test_image_to_pdf_creates_multi_page_pdf(client):
    img1 = make_image_bytes(fmt="PNG", size=(200, 300), color=(255, 0, 0))
    img2 = make_image_bytes(fmt="JPEG", size=(200, 300), color=(0, 0, 255))

    res = client.post(
        endpoints.IMAGE_TO_PDF,
        files=[
            ("files", ("one.png", img1, "image/png")),
            ("files", ("two.jpg", img2, "image/jpeg")),
        ],
        data={"page_size": "A4", "fit": "inside"},
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "application/pdf"
    reader = PdfReader(io.BytesIO(res.content))
    assert len(reader.pages) == 2


def test_pdf_to_image_single_page_returns_image(client):
    pdf = make_pdf_bytes(num_pages=1)
    res = client.post(
        endpoints.PDF_TO_IMAGE,
        files={"file": ("single.pdf", pdf, "application/pdf")},
        data={"format": "png", "dpi": "96", "pages": "all"},
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "image/png"
    img = Image.open(io.BytesIO(res.content))
    assert img.size[0] > 0


def test_pdf_to_image_multi_page_returns_zip(client):
    pdf = make_pdf_bytes(num_pages=2)
    res = client.post(
        endpoints.PDF_TO_IMAGE,
        files={"file": ("multi.pdf", pdf, "application/pdf")},
        data={"format": "jpg", "dpi": "72", "pages": "all"},
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "application/zip"
    with zipfile.ZipFile(io.BytesIO(res.content)) as zf:
        jpgs = [n for n in zf.namelist() if n.lower().endswith(".jpg")]
        assert len(jpgs) == 2


def test_pdf_to_markdown_returns_markdown(client):
    pdf = make_pdf_bytes(num_pages=1)
    res = client.post(
        endpoints.PDF_TO_MARKDOWN,
        files={"file": ("notes.pdf", pdf, "application/pdf")},
    )

    assert res.status_code == 200
    assert "text/markdown" in res.headers.get("content-type", "")


def test_word_to_markdown_extracts_text(client):
    doc = Document()
    doc.add_heading("Judul Dokumen", level=1)
    doc.add_paragraph("Isi paragraf pengujian.")
    buf = io.BytesIO()
    doc.save(buf)

    res = client.post(
        endpoints.WORD_TO_MARKDOWN,
        files={
            "file": (
                "sample.docx",
                buf.getvalue(),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        },
    )

    assert res.status_code == 200
    assert "text/markdown" in res.headers.get("content-type", "")
    assert "Isi paragraf pengujian" in res.text
