from __future__ import annotations

import os
import re
import sqlite3
from pathlib import Path
from typing import Any

from flask import Flask, jsonify, redirect, render_template, request, url_for
from openpyxl import load_workbook
from werkzeug.utils import secure_filename

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_DB_PATH = BASE_DIR / "instance" / "putzplan.sqlite3"
UPLOAD_DIR = BASE_DIR / "instance" / "uploads"
DEFAULT_WORKBOOK = BASE_DIR / "Azubis-Hallen-Putzeinteilung.xlsm"
SHEET_NAME = "Putzerfahrung"
AREA_COLUMNS = range(4, 17)  # D-P
NAME_COLUMN = 3  # C
PROFESSION_COLUMN = 19  # S
FIRST_APPRENTICE_ROW = 3
DEFAULT_COLUMNS = ["azubi_name", "ausbildungsberuf", "lehrjahr"]
DISPLAY_COLUMNS = [("azubi_name", "Azubi"), ("ausbildungsberuf", "Ausbildungsberuf")]
YEAR_COLUMN = {"name": "lehrjahr", "label": "Lehrjahr", "is_year": True}
PROFESSION_ORDER = ["ik", "ebt", "eat", "mechatroniker", "zerspanungsmechaniker", "tpd", "fh-dual"]


def connect(db_path: Path) -> sqlite3.Connection:
    db_path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(db_path)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def init_db(db_path: Path) -> None:
    with connect(db_path) as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS apprentices (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                azubi_name TEXT NOT NULL,
                ausbildungsberuf TEXT NOT NULL DEFAULT '',
                lehrjahr TEXT NOT NULL DEFAULT ''
            )
            """
        )
        apprentice_columns = {
            row["name"] for row in connection.execute("PRAGMA table_info(apprentices)")
        }
        if "lehrjahr" not in apprentice_columns:
            connection.execute(
                "ALTER TABLE apprentices ADD COLUMN lehrjahr TEXT NOT NULL DEFAULT ''"
            )
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS cell_styles (
                apprentice_id INTEGER NOT NULL,
                column_name TEXT NOT NULL,
                bg_color TEXT NOT NULL DEFAULT '#ffffff',
                PRIMARY KEY (apprentice_id, column_name),
                FOREIGN KEY (apprentice_id) REFERENCES apprentices(id) ON DELETE CASCADE
            )
            """
        )
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS column_labels (
                column_name TEXT PRIMARY KEY,
                label TEXT NOT NULL
            )
            """
        )
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS profession_colors (
                profession TEXT PRIMARY KEY,
                bg_color TEXT NOT NULL DEFAULT '#ffffff'
            )
            """
        )
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS column_layout (
                column_name TEXT PRIMARY KEY,
                display_order INTEGER,
                width INTEGER
            )
            """
        )
        connection.commit()


def slugify_column(label: str, existing: set[str]) -> str:
    slug = re.sub(r"[^a-z0-9_]+", "_", label.strip().lower()).strip("_")
    if not slug:
        slug = "bereich"
    if slug[0].isdigit():
        slug = f"bereich_{slug}"
    candidate = slug
    counter = 2
    while candidate in existing or candidate in DEFAULT_COLUMNS or candidate == "id":
        candidate = f"{slug}_{counter}"
        counter += 1
    existing.add(candidate)
    return candidate


def quote_identifier(identifier: str) -> str:
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", identifier):
        raise ValueError(f"Invalid SQLite identifier: {identifier}")
    return f'"{identifier}"'


def get_area_columns(connection: sqlite3.Connection) -> list[sqlite3.Row]:
    return connection.execute(
        "SELECT column_name, label FROM column_labels ORDER BY rowid"
    ).fetchall()


def ensure_area_columns(connection: sqlite3.Connection, labels: list[str]) -> list[str]:
    existing_db = {
        row["name"] for row in connection.execute("PRAGMA table_info(apprentices)")
    }
    used = set(existing_db)
    columns: list[str] = []
    for label in labels:
        preferred = re.sub(r"[^a-z0-9_]+", "_", label.strip().lower()).strip("_")
        preferred = preferred or "bereich"
        if preferred[0].isdigit():
            preferred = f"bereich_{preferred}"
        if preferred in existing_db and preferred not in DEFAULT_COLUMNS and preferred != "id":
            column_name = preferred
        else:
            column_name = slugify_column(label, used)
            connection.execute(
                f"ALTER TABLE apprentices ADD COLUMN "
                f"{quote_identifier(column_name)} TEXT NOT NULL DEFAULT ''"
            )
        connection.execute(
            "INSERT INTO column_labels (column_name, label) VALUES (?, ?)",
            (column_name, label),
        )
        connection.execute(
            """
            INSERT OR IGNORE INTO column_layout (column_name, display_order, width)
            VALUES (?, (SELECT COALESCE(MAX(display_order), 1) + 1 FROM column_layout), 160)
            """,
            (column_name,),
        )
        columns.append(column_name)
    return columns


def replace_apprentices(
    connection: sqlite3.Connection,
    rows: list[dict[str, Any]],
    area_labels: list[str],
) -> None:
    connection.execute("DELETE FROM cell_styles")
    connection.execute("DELETE FROM apprentices")
    connection.execute("DELETE FROM column_labels")
    area_columns = ensure_area_columns(connection, area_labels)
    insert_columns = [*DEFAULT_COLUMNS, *area_columns]
    placeholders = ", ".join("?" for _ in insert_columns)
    quoted_columns = ", ".join(quote_identifier(column) for column in insert_columns)
    sql = f"INSERT INTO apprentices ({quoted_columns}) VALUES ({placeholders})"
    for row in rows:
        values = [row.get(column, "") for column in DEFAULT_COLUMNS]
        values.extend(row.get(label, "") for label in area_labels)
        connection.execute(sql, values)
    connection.commit()


def cell_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def is_summary_name(name: str) -> bool:
    return name.strip().casefold() == "eingewiesene azubis"


def read_workbook(path: Path) -> tuple[list[str], list[dict[str, str]]]:
    workbook = load_workbook(path, data_only=True, read_only=True, keep_vba=True)
    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f'Das Arbeitsblatt "{SHEET_NAME}" wurde nicht gefunden.')
    worksheet = workbook[SHEET_NAME]
    area_labels = [cell_text(worksheet.cell(row=2, column=column).value) for column in AREA_COLUMNS]
    area_labels = [label for label in area_labels if label]
    rows: list[dict[str, str]] = []
    for row_index in range(FIRST_APPRENTICE_ROW, worksheet.max_row + 1):
        name = cell_text(worksheet.cell(row=row_index, column=NAME_COLUMN).value)
        profession = cell_text(worksheet.cell(row=row_index, column=PROFESSION_COLUMN).value)
        if not name and not profession:
            continue
        if is_summary_name(name):
            continue
        row = {"azubi_name": name, "ausbildungsberuf": profession, "lehrjahr": ""}
        for offset, label in enumerate(area_labels, start=4):
            row[label] = cell_text(worksheet.cell(row=row_index, column=offset).value)
        rows.append(row)
    return area_labels, rows


def import_workbook(path: Path, db_path: Path) -> int:
    init_db(db_path)
    area_labels, rows = read_workbook(path)
    with connect(db_path) as connection:
        replace_apprentices(connection, rows, area_labels)
    return len(rows)


def numeric_value(value: Any) -> float:
    text = cell_text(value).replace(",", ".")
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def format_total(value: float) -> str:
    if value.is_integer():
        return str(int(value))
    return f"{value:.2f}".rstrip("0").rstrip(".")


def build_summary_row(
    rows: list[dict[str, Any]],
    columns: list[dict[str, str]],
    area_column_names: list[str],
) -> dict[str, Any] | None:
    if not rows or not area_column_names:
        return None
    summary: dict[str, Any] = {
        "id": "summary",
        "azubi_name": "eingewiesene Azubis",
        "ausbildungsberuf": "",
        "lehrjahr": "",
        "is_summary": True,
    }
    row_count = len(rows)
    for column_name in area_column_names:
        total = sum(numeric_value(row.get(column_name, "")) for row in rows)
        summary[column_name] = f"{format_total(total)}/{row_count}"
    summary["styles"] = {column["name"]: "#ffb3b3" for column in columns}
    return summary


def profession_rank(profession: str) -> int:
    normalized = profession.strip().casefold()
    if normalized in PROFESSION_ORDER:
        return PROFESSION_ORDER.index(normalized)
    for index, expected in enumerate(PROFESSION_ORDER):
        if expected in normalized:
            return index
    return len(PROFESSION_ORDER)


def year_value(value: Any) -> int:
    try:
        year = int(cell_text(value))
    except ValueError:
        return 0
    return year if year in {1, 2, 3, 4} else 0


def sort_apprentice_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return sorted(
        rows,
        key=lambda row: (
            profession_rank(row.get("ausbildungsberuf", "")),
            -year_value(row.get("lehrjahr", "")),
            tuple(-ord(character.casefold()) for character in row.get("azubi_name", "")),
        ),
    )


def create_app() -> Flask:
    app = Flask(__name__, instance_relative_config=True, template_folder="templates")
    app.config.from_mapping(
        DATABASE=Path(os.environ.get("PUTZPLAN_DB", DEFAULT_DB_PATH)),
        UPLOAD_FOLDER=UPLOAD_DIR,
    )
    init_db(app.config["DATABASE"])

    def load_table() -> tuple[list[dict[str, str]], list[dict[str, Any]]]:
        with connect(app.config["DATABASE"]) as connection:
            area_columns = get_area_columns(connection)
            layout_rows = connection.execute(
                "SELECT column_name, display_order, width FROM column_layout"
            ).fetchall()
            layout = {row["column_name"]: dict(row) for row in layout_rows}
            base_columns = [
                {
                    "name": name,
                    "label": label,
                    "width": layout.get(name, {}).get("width") or 160,
                    "default_order": index,
                }
                for index, (name, label) in enumerate(DISPLAY_COLUMNS, start=1)
            ]
            area_column_list = [
                {
                    "name": row["column_name"],
                    "label": row["label"],
                    "width": layout.get(row["column_name"], {}).get("width") or 160,
                    "default_order": index,
                }
                for index, row in enumerate(area_columns, start=len(DISPLAY_COLUMNS) + 1)
            ]
            sortable_columns = [*base_columns, *area_column_list]
            sortable_columns.sort(
                key=lambda column: (
                    layout.get(column["name"], {}).get("display_order")
                    or column["default_order"]
                )
            )
            columns = [
                *sortable_columns,
                {**YEAR_COLUMN, "width": layout.get("lehrjahr", {}).get("width") or 110},
            ]
            select_columns = ", ".join(
                ["id", *[quote_identifier(column["name"]) for column in columns]]
            )
            rows = [
                dict(row)
                for row in connection.execute(
                    f"SELECT {select_columns} FROM apprentices ORDER BY id"
                )
            ]
            styles = connection.execute(
                "SELECT apprentice_id, column_name, bg_color FROM cell_styles"
            ).fetchall()
            profession_colors = connection.execute(
                "SELECT profession, bg_color FROM profession_colors ORDER BY profession"
            ).fetchall()
        style_map = {
            (row["apprentice_id"], row["column_name"]): row["bg_color"]
            for row in styles
        }
        profession_color_map = {
            row["profession"]: row["bg_color"] for row in profession_colors
        }
        rows = sort_apprentice_rows(rows)
        area_column_names = [column["name"] for column in columns if column["name"] not in DEFAULT_COLUMNS]
        for row in rows:
            profession_color = profession_color_map.get(row["ausbildungsberuf"], "")
            row["styles"] = {}
            for column in columns:
                color = style_map.get((row["id"], column["name"]), "")
                if column["name"] in {"azubi_name", "ausbildungsberuf"} and profession_color:
                    color = profession_color
                row["styles"][column["name"]] = color

        summary = build_summary_row(rows, columns, area_column_names)
        if summary:
            rows.append(summary)
        return columns, rows

    @app.get("/")
    def index():
        columns, rows = load_table()
        return render_template("index.html", columns=columns, rows=rows)

    @app.get("/profession-colors")
    def profession_colors():
        with connect(app.config["DATABASE"]) as connection:
            professions = [
                row["ausbildungsberuf"]
                for row in connection.execute(
                    """
                    SELECT DISTINCT ausbildungsberuf
                    FROM apprentices
                    WHERE ausbildungsberuf != ''
                    ORDER BY ausbildungsberuf
                    """
                )
            ]
            colors = {
                row["profession"]: row["bg_color"]
                for row in connection.execute("SELECT profession, bg_color FROM profession_colors")
            }
        return render_template(
            "profession_colors.html", professions=professions, colors=colors
        )

    @app.get("/manual-data")
    def manual_data():
        imported = import_workbook(DEFAULT_WORKBOOK, app.config["DATABASE"])
        return f"Importiert: {imported} Azubis\n", 200, {"Content-Type": "text/plain; charset=utf-8"}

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
            connection.execute(
                f"UPDATE apprentices SET {column} = ? WHERE id = ?",
                (value, apprentice_id),
            )
            connection.commit()
        return jsonify(ok=True)

    @app.post("/api/column-layout")
    def update_column_layout():
        data = request.get_json(force=True)
        columns = [column for column in data.get("columns", []) if column != "lehrjahr"]
        with connect(app.config["DATABASE"]) as connection:
            for display_order, column_name in enumerate(columns, start=1):
                connection.execute(
                    """
                    INSERT INTO column_layout (column_name, display_order)
                    VALUES (?, ?)
                    ON CONFLICT(column_name)
                    DO UPDATE SET display_order = excluded.display_order
                    """,
                    (column_name, display_order),
                )
            connection.commit()
        return jsonify(ok=True)

    @app.post("/api/column-width")
    def update_column_width():
        data = request.get_json(force=True)
        width = max(80, min(int(data.get("width", 160)), 800))
        with connect(app.config["DATABASE"]) as connection:
            connection.execute(
                """
                INSERT INTO column_layout (column_name, width)
                VALUES (?, ?)
                ON CONFLICT(column_name) DO UPDATE SET width = excluded.width
                """,
                (data["column"], width),
            )
            connection.commit()
        return jsonify(ok=True)

    @app.post("/api/color")
    def update_color():
        data = request.get_json(force=True)
        updates = data.get("updates") or [data]
        with connect(app.config["DATABASE"]) as connection:
            for update in updates:
                connection.execute(
                    """
                    INSERT INTO cell_styles (apprentice_id, column_name, bg_color)
                    VALUES (?, ?, ?)
                    ON CONFLICT(apprentice_id, column_name)
                    DO UPDATE SET bg_color = excluded.bg_color
                    """,
                    (
                        int(update["id"]),
                        update["column"],
                        update.get("color", data.get("color", "#ffffff")),
                    ),
                )
            connection.commit()
        return jsonify(ok=True)

    @app.post("/api/profession-color")
    def update_profession_color():
        data = request.get_json(force=True)
        with connect(app.config["DATABASE"]) as connection:
            connection.execute(
                """
                INSERT INTO profession_colors (profession, bg_color)
                VALUES (?, ?)
                ON CONFLICT(profession) DO UPDATE SET bg_color = excluded.bg_color
                """,
                (data["profession"], data.get("color", "#ffffff")),
            )
            connection.commit()
        return jsonify(ok=True)

    @app.post("/api/apprentices")
    def add_apprentice():
        with connect(app.config["DATABASE"]) as connection:
            connection.execute(
                "INSERT INTO apprentices (azubi_name, ausbildungsberuf) VALUES (?, ?)",
                ("Neuer Azubi", ""),
            )
            connection.commit()
        return redirect(url_for("index"))

    @app.post("/api/apprentices/<int:apprentice_id>/delete")
    def delete_apprentice(apprentice_id: int):
        with connect(app.config["DATABASE"]) as connection:
            connection.execute("DELETE FROM apprentices WHERE id = ?", (apprentice_id,))
            connection.commit()
        return redirect(url_for("index"))

    return app


app = create_app()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=4030, debug=True)
