import io

from PIL import Image
from pypdf import PdfReader

from tests import endpoints
from tests.conftest import (
    make_image_bytes,
    make_noise_image_bytes,
    make_pdf_with_image,
)


def test_compress_pdf_extreme_reduces_size_significantly(client):
    pdf = make_pdf_with_image()
    res = client.post(
        endpoints.COMPRESS_PDF,
        files={"file": ("heavy.pdf", pdf, "application/pdf")},
        data={"compression_level": "extreme"},
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "application/pdf"
    assert "X-Original-Size" in res.headers
    assert "X-Compressed-Size" in res.headers
    assert len(res.content) < len(pdf) * 0.8
    reader = PdfReader(io.BytesIO(res.content))
    assert len(reader.pages) == 1


def test_compress_pdf_stronger_level_not_larger_than_low(client):
    pdf = make_pdf_with_image(seed=7)
    res_low = client.post(
        endpoints.COMPRESS_PDF,
        files={"file": ("doc.pdf", pdf, "application/pdf")},
        data={"compression_level": "low"},
    )
    res_extreme = client.post(
        endpoints.COMPRESS_PDF,
        files={"file": ("doc.pdf", pdf, "application/pdf")},
        data={"compression_level": "extreme"},
    )

    assert res_low.status_code == 200
    assert res_extreme.status_code == 200
    assert len(res_extreme.content) <= len(res_low.content)


def test_compress_image_reduces_size_on_textured_image(client):
    img_bytes = make_noise_image_bytes(fmt="JPEG", size=(900, 900), quality=95)
    res = client.post(
        endpoints.COMPRESS_IMAGE,
        files={"file": ("photo.jpg", img_bytes, "image/jpeg")},
        data={"compression_level": "high"},
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "image/jpeg"
    assert "X-Original-Size" in res.headers
    assert len(res.content) < len(img_bytes)
    out_img = Image.open(io.BytesIO(res.content))
    assert out_img.size[0] > 0 and out_img.size[1] > 0


def test_compress_image_to_target_rejects_out_of_range_target_kb(client):
    img_bytes = make_image_bytes(fmt="JPEG", size=(300, 300))
    res = client.post(
        endpoints.COMPRESS_IMAGE_TO_TARGET,
        files={"file": ("photo.jpg", img_bytes, "image/jpeg")},
        data={"target_kb": "10"},  # di bawah batas minimum 50 KB
    )
    assert res.status_code == 400


def test_compress_image_to_target_within_limit(client):
    img_bytes = make_noise_image_bytes(fmt="JPEG", size=(1000, 1000), quality=95)
    res = client.post(
        endpoints.COMPRESS_IMAGE_TO_TARGET,
        files={"file": ("ktp.jpg", img_bytes, "image/jpeg")},
        data={"target_kb": "150"},
    )
    assert res.status_code == 200
    assert res.headers.get("content-type") == "image/jpeg"
    assert len(res.content) <= 150 * 1024


def test_remove_watermark_image_auto_mode(client):
    img_bytes = make_image_bytes(fmt="JPEG", size=(400, 500), color=(255, 255, 255))
    res = client.post(
        endpoints.REMOVE_WATERMARK,
        files={"file": ("scan.jpg", img_bytes, "image/jpeg")},
        data={"mode": "auto"},
    )
    assert res.status_code == 200
    assert res.headers.get("content-type") == "image/jpeg"
    out_img = Image.open(io.BytesIO(res.content))
    assert out_img.size == (400, 500)
