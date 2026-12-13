from tests import endpoints


def test_home_returns_html(client):
    res = client.get(endpoints.HOME)
    assert res.status_code == 200
    assert "text/html" in res.headers.get("content-type", "")


def test_static_script_served(client):
    res = client.get(endpoints.STATIC_SCRIPT)
    assert res.status_code == 200
    assert "escapeHtml" in res.text


def test_unknown_route_returns_404(client):
    res = client.get("/endpoint-yang-tidak-ada")
    assert res.status_code == 404


def test_docs_disabled_by_default(client):
    """Swagger /docs dinonaktifkan secara default demi keamanan produksi."""
    res = client.get("/docs")
    assert res.status_code == 404
