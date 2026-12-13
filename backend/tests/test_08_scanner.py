
import converter
import cv2
import numpy as np

from tests import endpoints


def _make_synthetic_document_image() -> tuple[bytes, list[list[int]]]:
    """
    Membuat gambar sintetis 600x800 berlatar gelap dengan kertas putih jelas
    pada koordinat sudut yang diketahui.
    """
    canvas = np.full((800, 600, 3), 25, dtype=np.uint8)
    expected_corners = [[80, 100], [520, 100], [520, 700], [80, 700]]
    pts = np.array(expected_corners, dtype=np.int32)
    cv2.fillPoly(canvas, [pts], (245, 245, 245))
    ok, buf = cv2.imencode(".jpg", canvas, [cv2.IMWRITE_JPEG_QUALITY, 95])
    assert ok
    return buf.tobytes(), expected_corners


def test_order_corners_sorts_tl_tr_br_bl():
    pts = np.array([[200, 300], [10, 20], [200, 20], [10, 300]], dtype="float32")
    ordered = converter._order_corners(pts)
    assert ordered[0].tolist() == [10.0, 20.0]    # top-left
    assert ordered[1].tolist() == [200.0, 20.0]   # top-right
    assert ordered[2].tolist() == [200.0, 300.0]  # bottom-right
    assert ordered[3].tolist() == [10.0, 300.0]   # bottom-left


def test_detect_boundary_opencv_locates_synthetic_document_corners(client, monkeypatch):
    monkeypatch.setattr(converter, "_detect_boundary_yolo", lambda img: None)
    img_bytes, expected_corners = _make_synthetic_document_image()

    res = client.post(
        endpoints.DETECT_BOUNDARY,
        files={"file": ("receipt.jpg", img_bytes, "image/jpeg")},
    )

    assert res.status_code == 200
    data = res.json()
    assert data.get("method") == "opencv"
    assert data.get("width", 0) > 0 and data.get("height", 0) > 0
    corners = data.get("corners")
    assert isinstance(corners, list) and len(corners) == 4

    for detected, expected in zip(corners, expected_corners):
        assert abs(detected[0] - expected[0]) <= 20
        assert abs(detected[1] - expected[1]) <= 20
