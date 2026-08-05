from __future__ import annotations

from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .database import connect, init_db, replace_apprentices

SHEET_NAME = "Putzerfahrung"
AREA_COLUMNS = range(4, 17)  # D-P
NAME_COLUMN = 3  # C
PROFESSION_COLUMN = 19  # S
FIRST_APPRENTICE_ROW = 3


def cell_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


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
        row = {"azubi_name": name, "ausbildungsberuf": profession}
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
