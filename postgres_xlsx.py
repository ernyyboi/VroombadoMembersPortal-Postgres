"""Small openpyxl-compatible row adapter backed by PostgreSQL JSONB.

The legacy application addresses each workbook as a worksheet and mutates rows
by index. This adapter preserves that API while moving runtime data out of XLSX.
The Excel files are only read by the one-time importer and used for report export.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Iterable


TABLE_NAME = "portal_workbook_sheets"


def database_url() -> str:
    url = os.environ.get("DATABASE_URL") or os.environ.get("RENDER_DATABASE_URL")
    if not url:
        raise RuntimeError("DATABASE_URL must be configured for PostgreSQL storage.")
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    return url


def connect():
    try:
        import psycopg
    except ImportError as exc:
        raise RuntimeError("Install psycopg[binary] to use PostgreSQL.") from exc
    return psycopg.connect(database_url(), connect_timeout=10)


def initialize_database() -> None:
    with connect() as connection, connection.cursor() as cursor:
        cursor.execute(
            f"""CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
                file_name TEXT PRIMARY KEY,
                sheet_name TEXT NOT NULL,
                headers JSONB NOT NULL DEFAULT '[]'::jsonb,
                rows JSONB NOT NULL DEFAULT '[]'::jsonb,
                updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
            )"""
        )
        cursor.execute(
            """CREATE TABLE IF NOT EXISTS portal_settings (
                setting_key TEXT PRIMARY KEY,
                setting_value JSONB NOT NULL,
                updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
            )"""
        )


def ensure_sheet(file_name: str | Path, sheet_name: str,
                 headers: Iterable[Any]) -> None:
    with connect() as connection, connection.cursor() as cursor:
        cursor.execute(
            f"""INSERT INTO {TABLE_NAME} (file_name, sheet_name, headers, rows)
               VALUES (%s, %s, %s::jsonb, '[]'::jsonb)
               ON CONFLICT (file_name) DO NOTHING""",
            (_file_key(file_name), sheet_name,
             json.dumps(list(headers), ensure_ascii=False, default=_json_value)),
        )


def get_setting(key: str, default: Any = None) -> Any:
    with connect() as connection, connection.cursor() as cursor:
        cursor.execute("SELECT setting_value FROM portal_settings WHERE setting_key = %s", (key,))
        row = cursor.fetchone()
    return row[0] if row else default


def set_setting(key: str, value: Any) -> None:
    payload = json.dumps(value, ensure_ascii=False, default=_json_value)
    with connect() as connection, connection.cursor() as cursor:
        cursor.execute(
            """INSERT INTO portal_settings (setting_key, setting_value, updated_at)
               VALUES (%s, %s::jsonb, NOW())
               ON CONFLICT (setting_key) DO UPDATE SET
                 setting_value = EXCLUDED.setting_value, updated_at = NOW()""",
            (key, payload),
        )


def _json_value(value: Any) -> Any:
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return value


def _file_key(path: str | Path) -> str:
    return Path(path).name


def replace_sheet(file_name: str | Path, sheet_name: str, values: Iterable[Iterable[Any]]) -> None:
    materialized = [list(row) for row in values]
    headers = materialized[0] if materialized else []
    rows = [row for row in materialized[1:] if any(value is not None for value in row)]
    with connect() as connection, connection.cursor() as cursor:
        cursor.execute(
            f"""INSERT INTO {TABLE_NAME} (file_name, sheet_name, headers, rows, updated_at)
               VALUES (%s, %s, %s::jsonb, %s::jsonb, NOW())
               ON CONFLICT (file_name) DO UPDATE SET
                 sheet_name = EXCLUDED.sheet_name, headers = EXCLUDED.headers,
                 rows = EXCLUDED.rows, updated_at = NOW()""",
            (
                _file_key(file_name),
                sheet_name,
                json.dumps(headers, ensure_ascii=False, default=_json_value),
                json.dumps(rows, ensure_ascii=False, default=_json_value),
            ),
        )


def read_sheet(file_name: str | Path) -> tuple[str, list[list[Any]]]:
    with connect() as connection, connection.cursor() as cursor:
        cursor.execute(
            f"SELECT sheet_name, headers, rows FROM {TABLE_NAME} WHERE file_name = %s",
            (_file_key(file_name),),
        )
        record = cursor.fetchone()
    if record is None:
        raise FileNotFoundError(f"PostgreSQL sheet {_file_key(file_name)!r} is not initialized.")
    sheet_name, headers, rows = record
    return sheet_name, [list(headers or []), *(list(row) for row in (rows or []))]


class Cell:
    def __init__(self, sheet: "Worksheet", row: int, column: int):
        self.sheet = sheet
        self.row = row
        self.column = column

    @property
    def value(self) -> Any:
        return self.sheet._get_value(self.row, self.column)

    @value.setter
    def value(self, value: Any) -> None:
        self.sheet._set_value(self.row, self.column, value)

    @property
    def column_letter(self) -> str:
        value = self.column
        result = ""
        while value:
            value, remainder = divmod(value - 1, 26)
            result = chr(65 + remainder) + result
        return result


class Worksheet:
    def __init__(self, title: str, values: Iterable[Iterable[Any]] | None = None):
        self.title = title
        self._rows = [list(row) for row in (values or [])]

    @property
    def max_row(self) -> int:
        return max(1, len(self._rows))

    @property
    def max_column(self) -> int:
        return max(1, max((len(row) for row in self._rows), default=0))

    def append(self, values: Iterable[Any]) -> None:
        self._rows.append(list(values))

    def cell(self, row: int, column: int) -> Cell:
        return Cell(self, row, column)

    def _get_value(self, row: int, column: int) -> Any:
        if row < 1 or column < 1 or row > len(self._rows):
            return None
        values = self._rows[row - 1]
        return values[column - 1] if column <= len(values) else None

    def _set_value(self, row: int, column: int, value: Any) -> None:
        if row < 1 or column < 1:
            raise ValueError("Row and column indexes are 1-based.")
        while len(self._rows) < row:
            self._rows.append([])
        values = self._rows[row - 1]
        while len(values) < column:
            values.append(None)
        values[column - 1] = value

    def iter_rows(self, min_row: int = 1, max_row: int | None = None,
                  min_col: int = 1, max_col: int | None = None,
                  values_only: bool = False):
        end_row = max_row if max_row is not None else self.max_row
        end_col = max_col if max_col is not None else self.max_column
        for row_number in range(min_row, end_row + 1):
            cells = [Cell(self, row_number, column) for column in range(min_col, end_col + 1)]
            yield tuple(cell.value for cell in cells) if values_only else tuple(cells)

    def delete_rows(self, row: int, amount: int = 1) -> None:
        if row >= 1:
            del self._rows[row - 1:row - 1 + max(0, amount)]


class Workbook:
    def __init__(self, values: Iterable[Iterable[Any]] | None = None,
                 file_name: str | Path | None = None, sheet_name: str = "Sheet"):
        self.active = Worksheet(sheet_name, values)
        self._file_name = str(file_name) if file_name is not None else None

    def __getitem__(self, sheet_name: str) -> Worksheet:
        if sheet_name != self.active.title:
            raise KeyError(sheet_name)
        return self.active

    def save(self, file_name: str | Path | None = None) -> None:
        target = file_name or self._file_name
        if target is None:
            raise ValueError("A virtual PostgreSQL workbook requires a file name when saved.")
        self._file_name = str(target)
        replace_sheet(target, self.active.title, self.active._rows)

    def close(self) -> None:
        return None


def load_workbook(file_name: str | Path, read_only: bool = False,
                  data_only: bool = False) -> Workbook:
    del read_only, data_only
    sheet_name, values = read_sheet(file_name)
    return Workbook(values, file_name=file_name, sheet_name=sheet_name)
