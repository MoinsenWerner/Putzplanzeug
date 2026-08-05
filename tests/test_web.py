from app.web import create_app


def test_index_renders_empty_table(tmp_path, monkeypatch):
    monkeypatch.setenv("PUTZPLAN_DB", str(tmp_path / "putzplan.sqlite3"))
    app = create_app()

    response = app.test_client().get("/")

    assert response.status_code == 200
    assert b"Putzplanzeug" in response.data
    assert b"Excel importieren" in response.data


def test_add_update_color_and_delete_apprentice(tmp_path, monkeypatch):
    monkeypatch.setenv("PUTZPLAN_DB", str(tmp_path / "putzplan.sqlite3"))
    app = create_app()
    client = app.test_client()

    add_response = client.post("/api/apprentices")
    assert add_response.status_code == 302

    update_response = client.post(
        "/api/cell", json={"id": 1, "column": "azubi_name", "value": "Grace Hopper"}
    )
    color_response = client.post(
        "/api/color", json={"id": 1, "column": "azubi_name", "color": "#ff0000"}
    )
    page = client.get("/")
    delete_response = client.post("/api/apprentices/1/delete")

    assert update_response.json == {"ok": True}
    assert color_response.json == {"ok": True}
    assert b"Grace Hopper" in page.data
    assert b"#ff0000" in page.data
    assert delete_response.status_code == 302
