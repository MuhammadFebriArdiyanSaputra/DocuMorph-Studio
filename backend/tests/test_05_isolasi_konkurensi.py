import asyncio
import io

import httpx
import main
from pypdf import PdfReader

from tests import endpoints
from tests.conftest import make_pdf_bytes


def test_concurrent_requests_with_identical_filenames_are_isolated(isolated_storage):
    """
    Memastikan banyak permintaan bersamaan dengan nama berkas identik ('same.pdf')
    tidak saling menimpa di disk dan masing-masing mengembalikan jumlah halaman yang benar.
    """
    pdf_1 = make_pdf_bytes(num_pages=1)
    pdf_2 = make_pdf_bytes(num_pages=3)
    pdf_3 = make_pdf_bytes(num_pages=5)

    async def _run_concurrent():
        transport = httpx.ASGITransport(app=main.app)
        async with httpx.AsyncClient(
            transport=transport, base_url="http://testserver"
        ) as async_client:
            tasks = [
                async_client.post(
                    endpoints.SPLIT_PDF,
                    files={endpoints.SPLIT_PDF_FILE_FIELD: ("same.pdf", pdf_1, "application/pdf")},
                    data={endpoints.SPLIT_PDF_MODE_FIELD: "range", endpoints.SPLIT_PDF_RANGES_FIELD: "1"},
                    headers={"X-Forwarded-For": "10.10.10.1"},
                ),
                async_client.post(
                    endpoints.SPLIT_PDF,
                    files={endpoints.SPLIT_PDF_FILE_FIELD: ("same.pdf", pdf_2, "application/pdf")},
                    data={endpoints.SPLIT_PDF_MODE_FIELD: "range", endpoints.SPLIT_PDF_RANGES_FIELD: "1-3"},
                    headers={"X-Forwarded-For": "10.10.10.2"},
                ),
                async_client.post(
                    endpoints.SPLIT_PDF,
                    files={endpoints.SPLIT_PDF_FILE_FIELD: ("same.pdf", pdf_3, "application/pdf")},
                    data={endpoints.SPLIT_PDF_MODE_FIELD: "range", endpoints.SPLIT_PDF_RANGES_FIELD: "1-5"},
                    headers={"X-Forwarded-For": "10.10.10.3"},
                ),
            ]
            return await asyncio.gather(*tasks)

    responses = asyncio.run(_run_concurrent())

    expected_pages = [1, 3, 5]
    for res, expected in zip(responses, expected_pages):
        assert res.status_code == 200
        reader = PdfReader(io.BytesIO(res.content))
        assert len(reader.pages) == expected

    assert list(isolated_storage["uploads"].iterdir()) == []
    assert list(isolated_storage["outputs"].iterdir()) == []
