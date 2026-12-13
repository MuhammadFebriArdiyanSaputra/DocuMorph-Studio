import os
import time

import utils

from tests import endpoints
from tests.conftest import make_pdf_bytes


def test_uploads_and_outputs_deleted_after_success(client, isolated_storage):
    pdf_a = make_pdf_bytes(1)
    pdf_b = make_pdf_bytes(1)

    res = client.post(
        endpoints.MERGE_PDF,
        files=[
            (endpoints.MERGE_PDF_FILES_FIELD, ("a.pdf", pdf_a, "application/pdf")),
            (endpoints.MERGE_PDF_FILES_FIELD, ("b.pdf", pdf_b, "application/pdf")),
        ],
    )
    assert res.status_code == 200
    assert list(isolated_storage["uploads"].iterdir()) == []
    assert list(isolated_storage["outputs"].iterdir()) == []


def test_uploads_deleted_after_failed_request(client, isolated_storage):
    res = client.post(
        endpoints.COMPRESS_PDF,
        files={"file": ("corrupt.pdf", b"%PDF-1.4\nCORRUPT_BODY", "application/pdf")},
    )
    assert res.status_code == 500
    assert list(isolated_storage["uploads"].iterdir()) == []
    assert list(isolated_storage["outputs"].iterdir()) == []


def test_cleanup_old_files_removes_expired_only(isolated_storage):
    old_file = isolated_storage["uploads"] / "expired.tmp"
    fresh_file = isolated_storage["outputs"] / "fresh.tmp"
    old_file.write_bytes(b"old")
    fresh_file.write_bytes(b"fresh")

    expired_mtime = time.time() - (utils.MAX_AGE_SECONDS + 120)
    os.utime(old_file, (expired_mtime, expired_mtime))

    utils.cleanup_old_files()

    assert not old_file.exists()
    assert fresh_file.exists()
