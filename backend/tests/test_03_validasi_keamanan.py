import pytest
import security

from tests import endpoints
from tests.conftest import make_pdf_bytes


@pytest.mark.security
def test_security_headers_present(client):
    res = client.get(endpoints.HOME)
    assert res.status_code == 200
    assert res.headers.get("X-Content-Type-Options") == "nosniff"
    assert res.headers.get("X-Frame-Options") == "SAMEORIGIN"
    assert "Content-Security-Policy" in res.headers
    assert "Referrer-Policy" in res.headers


@pytest.mark.security
def test_reject_spoofed_magic_bytes_pdf(client):
    fake_pdf = b"MZ\x90\x00\x03\x00\x00\x00FAKE_EXE_CONTENT"
    res = client.post(
        endpoints.COMPRESS_PDF,
        files={"file": ("evil.pdf", fake_pdf, "application/pdf")},
    )
    assert res.status_code == 400
    assert "tidak sesuai" in res.json()["detail"].lower()


@pytest.mark.security
def test_reject_disallowed_extension(client):
    res = client.post(
        endpoints.PDF_TO_WORD,
        files={"file": ("payload.sh", b"#!/bin/bash\nid", "text/plain")},
    )
    assert res.status_code == 400
    assert "tidak diizinkan" in res.json()["detail"].lower()


@pytest.mark.security
def test_reject_empty_file(client):
    res = client.post(
        endpoints.COMPRESS_PDF,
        files={"file": ("empty.pdf", b"", "application/pdf")},
    )
    assert res.status_code == 400


@pytest.mark.security
def test_sanitize_filename_prevents_path_traversal_and_crlf():
    assert security.sanitize_filename("../../../etc/passwd") == "passwd"
    assert security.sanitize_filename("..\\..\\windows\\system32\\cmd.exe") == "cmd.exe"
    crlf = security.sanitize_filename("doc\r\nX-Injected: evil\r\n.pdf")
    assert "\r" not in crlf and "\n" not in crlf


@pytest.mark.security
def test_reject_oversized_file(client, monkeypatch):
    monkeypatch.setattr(security, "MAX_SINGLE_FILE_SIZE", 200)
    big_pdf = make_pdf_bytes(num_pages=2)
    assert len(big_pdf) > 200

    res = client.post(
        endpoints.COMPRESS_PDF,
        files={"file": ("big.pdf", big_pdf, "application/pdf")},
    )
    assert res.status_code == 413


@pytest.mark.security
def test_rate_limit_blocks_excessive_requests_even_with_spoofed_header(client):
    """
    Memastikan rate limit tetap memblokir walau klien mencoba mengganti header
    X-Forwarded-For di setiap permintaan (default TRUST_PROXY_HEADERS=false).
    """
    last_status = None
    for i in range(45):
        res = client.post(
            endpoints.PDF_TO_WORD,
            files={"file": ("bad.sh", b"echo hi", "text/plain")},
            headers={"X-Forwarded-For": f"203.0.113.{i + 1}"},
        )
        last_status = res.status_code
        if last_status == 429:
            break

    assert last_status == 429
