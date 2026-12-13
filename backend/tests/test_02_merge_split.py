import io
import zipfile

import pytest
from pypdf import PdfReader

from tests import endpoints
from tests.conftest import make_pdf_bytes, make_pdf_with_text


def test_merge_pdf_preserves_total_pages_and_order(client):
    pdf_a = make_pdf_with_text(["DOC_A_PAGE_1", "DOC_A_PAGE_2"])
    pdf_b = make_pdf_with_text(["DOC_B_PAGE_1"])

    res = client.post(
        endpoints.MERGE_PDF,
        files=[
            (endpoints.MERGE_PDF_FILES_FIELD, ("a.pdf", pdf_a, "application/pdf")),
            (endpoints.MERGE_PDF_FILES_FIELD, ("b.pdf", pdf_b, "application/pdf")),
        ],
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "application/pdf"
    reader = PdfReader(io.BytesIO(res.content))
    assert len(reader.pages) == 3
    extracted = [page.extract_text() for page in reader.pages]
    assert "DOC_A_PAGE_1" in extracted[0]
    assert "DOC_A_PAGE_2" in extracted[1]
    assert "DOC_B_PAGE_1" in extracted[2]


def test_split_pdf_by_ranges_preserves_selected_pages(client):
    pdf = make_pdf_with_text(["PAGE_ONE", "PAGE_TWO", "PAGE_THREE", "PAGE_FOUR"])

    res = client.post(
        endpoints.SPLIT_PDF,
        files={endpoints.SPLIT_PDF_FILE_FIELD: ("doc.pdf", pdf, "application/pdf")},
        data={
            endpoints.SPLIT_PDF_MODE_FIELD: "range",
            endpoints.SPLIT_PDF_RANGES_FIELD: "2-3",
        },
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "application/pdf"
    reader = PdfReader(io.BytesIO(res.content))
    assert len(reader.pages) == 2
    assert "PAGE_TWO" in reader.pages[0].extract_text()
    assert "PAGE_THREE" in reader.pages[1].extract_text()


def test_split_pdf_every_n_returns_zip(client):
    pdf = make_pdf_bytes(num_pages=4)

    res = client.post(
        endpoints.SPLIT_PDF,
        files={endpoints.SPLIT_PDF_FILE_FIELD: ("doc.pdf", pdf, "application/pdf")},
        data={
            endpoints.SPLIT_PDF_MODE_FIELD: "every",
            endpoints.SPLIT_PDF_EVERY_N_FIELD: "2",
        },
    )

    assert res.status_code == 200
    assert res.headers.get("content-type") == "application/zip"
    with zipfile.ZipFile(io.BytesIO(res.content)) as zf:
        pdf_names = [n for n in zf.namelist() if n.endswith(".pdf")]
        assert len(pdf_names) == 2


@pytest.mark.parametrize(
    "bad_range",
    ["1-2; rm -rf /", "99", "5-2", "0", "abc", ""],
)
def test_split_pdf_rejects_invalid_ranges(client, bad_range):
    pdf = make_pdf_bytes(num_pages=3)

    res = client.post(
        endpoints.SPLIT_PDF,
        files={endpoints.SPLIT_PDF_FILE_FIELD: ("doc.pdf", pdf, "application/pdf")},
        data={
            endpoints.SPLIT_PDF_MODE_FIELD: "range",
            endpoints.SPLIT_PDF_RANGES_FIELD: bad_range,
        },
    )

    assert res.status_code == 400
