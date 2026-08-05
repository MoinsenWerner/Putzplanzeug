from __future__ import annotations

import re
import sqlite3
from pathlib import Path
from typing import Any

DEFAULT_COLUMNS = ["azubi_name", "ausbildungsberuf"]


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
                ausbildungsberuf TEXT NOT NULL DEFAULT ''
            )
            """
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
        preferred = re.sub(r"[^a-z0-9_]+", "_", label.strip().lower()).strip("_") or "bereich"
        if preferred[0].isdigit():
            preferred = f"bereich_{preferred}"
        if preferred in existing_db and preferred not in DEFAULT_COLUMNS and preferred != "id":
            column_name = preferred
        else:
            column_name = slugify_column(label, used)
            connection.execute(
                f"ALTER TABLE apprentices ADD COLUMN {quote_identifier(column_name)} TEXT NOT NULL DEFAULT ''"
            )
        connection.execute(
            "INSERT INTO column_labels (column_name, label) VALUES (?, ?)",
            (column_name, label),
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
    sql = (
        f"INSERT INTO apprentices ({', '.join(quote_identifier(c) for c in insert_columns)}) "
        f"VALUES ({placeholders})"
    )
    for row in rows:
        values = [row.get(column, "") for column in DEFAULT_COLUMNS]
        values.extend(row.get(label, "") for label in area_labels)
        connection.execute(sql, values)
    connection.commit()
