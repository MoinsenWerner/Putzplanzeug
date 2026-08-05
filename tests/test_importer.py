from pathlib import Path

from openpyxl import Workbook

from app.database import connect, get_area_columns
from app.importer import import_workbook, read_workbook


def create_workbook(path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Putzerfahrung"
    worksheet.cell(row=2, column=4, value="Halle A")
    worksheet.cell(row=2, column=5, value="Halle B")
    worksheet.cell(row=3, column=3, value="Ada Lovelace")
    worksheet.cell(row=3, column=4, value="1")
    worksheet.cell(row=3, column=5, value="2")
    worksheet.cell(row=3, column=19, value="Fachinformatikerin")
    workbook.save(path)


def test_read_workbook_reads_expected_columns(tmp_path):
    workbook_path = tmp_path / "plan.xlsx"
    create_workbook(workbook_path)

    areas, rows = read_workbook(workbook_path)

    assert areas == ["Halle A", "Halle B"]
    assert rows == [
        {
            "azubi_name": "Ada Lovelace",
            "ausbildungsberuf": "Fachinformatikerin",
            "Halle A": "1",
            "Halle B": "2",
        }
    ]


def test_import_workbook_persists_rows_and_columns(tmp_path):
    workbook_path = tmp_path / "plan.xlsx"
    db_path = tmp_path / "putzplan.sqlite3"
    create_workbook(workbook_path)

    imported = import_workbook(workbook_path, db_path)

    assert imported == 1
    with connect(db_path) as connection:
        columns = get_area_columns(connection)
        row = connection.execute(
            'SELECT azubi_name, ausbildungsberuf, "halle_a", "halle_b" FROM apprentices'
        ).fetchone()
    assert [column["label"] for column in columns] == ["Halle A", "Halle B"]
    assert dict(row) == {
        "azubi_name": "Ada Lovelace",
        "ausbildungsberuf": "Fachinformatikerin",
        "halle_a": "1",
        "halle_b": "2",
    }
