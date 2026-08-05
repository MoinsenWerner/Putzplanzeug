from __future__ import annotations

import os
from pathlib import Path

from flask import Flask, jsonify, redirect, render_template, request, url_for
from werkzeug.utils import secure_filename

from .database import connect, get_area_columns, init_db, quote_identifier
from .importer import import_workbook

BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_DB_PATH = BASE_DIR / "instance" / "putzplan.sqlite3"
UPLOAD_DIR = BASE_DIR / "instance" / "uploads"
DISPLAY_COLUMNS = [("azubi_name", "Azubi"), ("ausbildungsberuf", "Ausbildungsberuf")]


def create_app() -> Flask:
    app = Flask(__name__, instance_relative_config=True, template_folder="../templates")
    app.config.from_mapping(
        DATABASE=Path(os.environ.get("PUTZPLAN_DB", DEFAULT_DB_PATH)),
        UPLOAD_FOLDER=UPLOAD_DIR,
    )
    init_db(app.config["DATABASE"])

    def load_table() -> tuple[list[dict[str, str]], list[dict[str, str]]]:
        with connect(app.config["DATABASE"]) as connection:
            area_columns = get_area_columns(connection)
            columns = [
                {"name": name, "label": label} for name, label in DISPLAY_COLUMNS
            ] + [dict(row) for row in area_columns]
            select_columns = ", ".join(["id", *[quote_identifier(c["name"]) for c in columns]])
            rows = [dict(row) for row in connection.execute(f"SELECT {select_columns} FROM apprentices ORDER BY id")]
            styles = connection.execute("SELECT apprentice_id, column_name, bg_color FROM cell_styles").fetchall()
        style_map = {(row["apprentice_id"], row["column_name"]): row["bg_color"] for row in styles}
        for row in rows:
            row["styles"] = {column["name"]: style_map.get((row["id"], column["name"]), "#ffffff") for column in columns}
        return columns, rows

    @app.get("/")
    def index():
        columns, rows = load_table()
        return render_template("index.html", columns=columns, rows=rows)

    @app.post("/import")
    def upload_import():
        file = request.files.get("workbook")
        if file is None or not file.filename:
            return redirect(url_for("index"))
        app.config["UPLOAD_FOLDER"].mkdir(parents=True, exist_ok=True)
        target = app.config["UPLOAD_FOLDER"] / secure_filename(file.filename)
        file.save(target)
        import_workbook(target, app.config["DATABASE"])
        return redirect(url_for("index"))

    @app.post("/api/cell")
    def update_cell():
        data = request.get_json(force=True)
        apprentice_id = int(data["id"])
        column = quote_identifier(data["column"])
        value = data.get("value", "")
        with connect(app.config["DATABASE"]) as connection:
            connection.execute(f"UPDATE apprentices SET {column} = ? WHERE id = ?", (value, apprentice_id))
            connection.commit()
        return jsonify(ok=True)

    @app.post("/api/color")
    def update_color():
        data = request.get_json(force=True)
        with connect(app.config["DATABASE"]) as connection:
            connection.execute(
                """
                INSERT INTO cell_styles (apprentice_id, column_name, bg_color)
                VALUES (?, ?, ?)
                ON CONFLICT(apprentice_id, column_name) DO UPDATE SET bg_color = excluded.bg_color
                """,
                (int(data["id"]), data["column"], data.get("color", "#ffffff")),
            )
            connection.commit()
        return jsonify(ok=True)

    @app.post("/api/apprentices")
    def add_apprentice():
        with connect(app.config["DATABASE"]) as connection:
            connection.execute("INSERT INTO apprentices (azubi_name, ausbildungsberuf) VALUES (?, ?)", ("Neuer Azubi", ""))
            connection.commit()
        return redirect(url_for("index"))

    @app.post("/api/apprentices/<int:apprentice_id>/delete")
    def delete_apprentice(apprentice_id: int):
        with connect(app.config["DATABASE"]) as connection:
            connection.execute("DELETE FROM apprentices WHERE id = ?", (apprentice_id,))
            connection.commit()
        return redirect(url_for("index"))

    return app
