"""One-time import of the existing Excel database into PostgreSQL.

Example:
  python import_excel_data.py --source-dir C:/path/to/OfflineWebApp --media-dir C:/path/to/persistent-media

By default existing PostgreSQL sheets are preserved. Pass --replace only when
intentionally re-importing and replacing those sheet snapshots.
"""

from __future__ import annotations

import argparse
import json
import shutil
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

from postgres_xlsx import connect, initialize_database, replace_sheet


WORKBOOKS = (
    ("BigBikeMembers.xlsx", "Members"),
    ("BigBikeEvents.xlsx", "Events"),
    ("BigBikeAttendance.xlsx", "Attendance"),
    ("BigBikeAccounts.xlsx", "Accounts"),
    ("BigBikeMerchandise.xlsx", "Merchandise"),
    ("BigBikeMerchPayments.xlsx", "Merch Payments"),
    ("BigBikeChat.xlsx", "Chat Messages"),
    ("BigBikeAnnouncements.xlsx", "Announcements"),
)
MEDIA_DIRECTORIES = (
    "member_photos", "merch_qr", "payment_proofs", "qr_codes", "system_branding"
)


def json_value(value):
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    return value


def rewrite_media_value(value):
    if not isinstance(value, str):
        return value
    for folder in MEDIA_DIRECTORIES:
        value = value.replace(f"/static/{folder}/", f"/media/{folder}/")
    return value


def main() -> int:
    parser = argparse.ArgumentParser(description="Import BigBike XLSX data into PostgreSQL.")
    parser.add_argument("--source-dir", required=True, type=Path, help="Folder containing the original XLSX files and static uploads")
    parser.add_argument("--media-dir", required=True, type=Path, help="Persistent directory for uploaded member and merchandise media")
    parser.add_argument("--replace", action="store_true", help="Replace rows for files that are already imported")
    args = parser.parse_args()

    source_dir = args.source_dir.resolve()
    media_dir = args.media_dir.resolve()
    if not source_dir.is_dir():
        parser.error(f"Source directory does not exist: {source_dir}")

    initialize_database()
    with connect() as connection, connection.cursor() as cursor:
        cursor.execute("SELECT file_name FROM portal_workbook_sheets")
        existing = {row[0] for row in cursor.fetchall()}

    if existing and not args.replace:
        parser.error("PostgreSQL already contains imported sheets. Use --replace only if you intend to overwrite them.")

    media_dir.mkdir(parents=True, exist_ok=True)
    source_static = source_dir / "static"
    for folder in MEDIA_DIRECTORIES:
        source = source_static / folder
        if source.is_dir():
            target = media_dir / folder
            target.mkdir(parents=True, exist_ok=True)
            for path in source.rglob("*"):
                if path.is_file():
                    destination = target / path.relative_to(source)
                    destination.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(path, destination)

    imported = 0
    for file_name, sheet_name in WORKBOOKS:
        path = source_dir / file_name
        if not path.is_file():
            print(f"Skip {file_name}: file not found")
            continue
        workbook = load_workbook(path, read_only=True, data_only=True)
        if sheet_name not in workbook.sheetnames:
            workbook.close()
            print(f"Skip {file_name}: sheet {sheet_name!r} not found")
            continue
        sheet = workbook[sheet_name]
        rows = [
            [rewrite_media_value(json_value(value)) for value in row]
            for row in sheet.iter_rows(values_only=True)
        ]
        workbook.close()
        replace_sheet(file_name, sheet_name, rows)
        data_rows = sum(1 for row in rows[1:] if any(value is not None for value in row))
        print(f"Imported {file_name}: {data_rows} rows")
        imported += 1

    branding_path = source_dir / "system_branding.json"
    if branding_path.is_file():
        try:
            branding = json.loads(branding_path.read_text(encoding="utf-8"))
            for key, value in branding.items():
                branding[key] = rewrite_media_value(value)
            with connect() as connection, connection.cursor() as cursor:
                cursor.execute(
                    """INSERT INTO portal_settings (setting_key, setting_value, updated_at)
                       VALUES ('branding', %s::jsonb, NOW())
                       ON CONFLICT (setting_key) DO UPDATE SET
                         setting_value = EXCLUDED.setting_value, updated_at = NOW()""",
                    (json.dumps(branding, ensure_ascii=False),),
                )
            print("Imported system branding settings")
        except (OSError, json.JSONDecodeError) as exc:
            parser.error(f"Could not read branding settings: {exc}")

    print(f"Done. Imported {imported} workbook(s). Media copied to {media_dir}.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
