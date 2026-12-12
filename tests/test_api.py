"""End-to-end přes Flask test client: upload, produkty, objednávka, storno."""
import datetime as dt
import io

import pytest

import fixture_excel


@pytest.fixture
def client(handler):
    import server
    return server.app.test_client()


def upload(client, path, name="trzby.xlsx"):
    with open(path, "rb") as f:
        return client.post("/api/config/upload", data={"file": (io.BytesIO(f.read()), name)},
                           content_type="multipart/form-data")


def test_upload_produkty_objednavka_storno(client, handler, source_xlsx):
    r = upload(client, source_xlsx)
    assert r.status_code == 200, r.json

    r = client.get("/api/products")
    assert r.status_code == 200
    assert r.json["day"] == dt.datetime.now().day
    assert len(r.json["products"]) == fixture_excel.PRODUCT_COUNT

    items = [{"name": "Náramek", "price": 750, "quantity": 1}]
    assert client.post("/api/order", json={"items": items, "total": 750}).status_code == 200
    assert client.post("/api/storno", json={"items": items, "total": 750}).status_code == 200
    r = client.post("/api/storno", json={"items": items, "total": 750})
    assert r.status_code == 400 and "750" in r.json["error"]


def test_opakovany_upload_archivuje(client, handler, source_xlsx):
    assert upload(client, source_xlsx).status_code == 200
    client.get("/api/products")
    client.post("/api/order", json={"items": [{"name": "Prsten", "price": 75, "quantity": 1}], "total": 75})
    r = upload(client, source_xlsx)  # stejný název - soubor se musí dát přepsat
    assert r.status_code == 200, r.json
    assert "archivu" in r.json["message"]


def test_upload_s_malo_dny_odmitne(client, handler, tmp_path):
    path = fixture_excel.build(str(tmp_path / "kratky.xlsx"), days=5)
    r = upload(client, path)
    assert r.status_code == 400 and "jen 5" in r.json["error"]
