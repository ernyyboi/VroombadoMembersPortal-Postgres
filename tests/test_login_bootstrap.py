import os
import sys
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from werkzeug.security import check_password_hash, generate_password_hash

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import postgres_xlsx


_sheets = {
    "BigBikeMembers.xlsx": (
        "Members",
        [
            [
                "Member ID", "Full Name", "Nickname", "Gender", "Birth Date",
                "Address", "Phone", "Email", "Emergency Contact", "Status",
                "Bike Model", "Plate Number", "Join Date", "Notes",
                "OR Expiration", "OR Number", "Renewal Date",
                "License Expiration", "License Renewal Date", "Photo", "Role",
            ],
            [
                "MEM-1", "Test Admin", "", "", "", "", "", "", "", "Active",
                "", "", "", "", "", "", "", "", "", "", "Member",
            ],
        ],
    ),
    "BigBikeAccounts.xlsx": (
        "Accounts",
        [
            [
                "Member ID", "Username", "Password Hash", "Access Role",
                "Active", "Must Change Password",
            ],
            [
                "MEM-1", "old-login", generate_password_hash("old-password"),
                "Super Admin", "Yes", "No",
            ],
            [
                "MEM-2", "other-user", generate_password_hash("keep-me"),
                "Member", "Yes", "No",
            ],
        ],
    ),
}


def _ensure_sheet(file_name, sheet_name, headers):
    _sheets.setdefault(Path(file_name).name, (sheet_name, [list(headers)]))


def _replace_sheet(file_name, sheet_name, values):
    _sheets[Path(file_name).name] = (
        sheet_name,
        [list(row) for row in values],
    )


def _read_sheet(file_name):
    return _sheets[Path(file_name).name]


postgres_xlsx.initialize_database = lambda: None
postgres_xlsx.ensure_sheet = _ensure_sheet
postgres_xlsx.replace_sheet = _replace_sheet
postgres_xlsx.read_sheet = _read_sheet
os.environ["SECRET_KEY"] = "test-only-secret"
os.environ["BOOTSTRAP_ADMIN_ID"] = "MEM-1"
os.environ["BOOTSTRAP_ADMIN_PASSWORD"] = "test-only-new-password"

import app


class LoginBootstrapTests(unittest.TestCase):
    def test_bootstrap_recovers_imported_super_admin_and_preserves_other_accounts(self):
        accounts = _sheets["BigBikeAccounts.xlsx"][1][1:]
        admin = next(row for row in accounts if row[0] == "MEM-1")
        other = next(row for row in accounts if row[0] == "MEM-2")

        self.assertEqual(admin[3], "Super Admin")
        self.assertTrue(check_password_hash(admin[2], "test-only-new-password"))
        self.assertTrue(check_password_hash(other[2], "keep-me"))
        member = _sheets["BigBikeMembers.xlsx"][1][1]
        self.assertEqual(member[20], "Super Admin")

        response = app.app.test_client().post(
            "/login",
            data={"member_id": "MEM-1", "password": "test-only-new-password"},
        )
        self.assertEqual(response.status_code, 302)
        self.assertTrue(response.headers["Location"].endswith("/dashboard"))

    def test_imported_and_legacy_uploaded_media_are_served_safely(self):
        with tempfile.TemporaryDirectory() as media_dir:
            media_root = Path(media_dir)
            for folder in ("member_photos", "merch_qr"):
                (media_root / folder).mkdir()
                (media_root / "static" / folder).mkdir(parents=True)
            (media_root / "member_photos" / "avatar.jpg").write_bytes(b"member image")
            (media_root / "static" / "member_photos" / "legacy.jpg").write_bytes(b"legacy member image")
            (media_root / "merch_qr" / "item.jpg").write_bytes(b"merch image")
            (media_root / "static" / "merch_qr" / "legacy.jpg").write_bytes(b"legacy merch image")
            original_media_dirs = app.MEDIA_DIRS.copy()
            original_legacy_media_dirs = app.LEGACY_MEDIA_DIRS.copy()
            app.MEDIA_DIRS.update({
                folder: media_root / folder
                for folder in ("member_photos", "merch_qr")
            })
            app.LEGACY_MEDIA_DIRS.update({
                folder: media_root / "static" / folder
                for folder in ("member_photos", "merch_qr")
            })
            self.addCleanup(app.MEDIA_DIRS.update, original_media_dirs)
            self.addCleanup(app.LEGACY_MEDIA_DIRS.update, original_legacy_media_dirs)

            client = app.app.test_client()
            for url, expected in (
                ("/media/member_photos/avatar.jpg", b"member image"),
                ("/media/member_photos/legacy.jpg", b"legacy member image"),
                ("/media/merch_qr/item.jpg", b"merch image"),
                ("/static/merch_qr/legacy.jpg", b"legacy merch image"),
            ):
                with self.subTest(url=url):
                    response = client.get(url)
                    self.assertEqual(response.status_code, 200)
                    self.assertEqual(response.data, expected)
                    response.close()
            self.assertEqual(client.get("/media/unlisted/file.jpg").status_code, 404)

    def test_chat_badge_counts_unread_messages_and_clears_after_reading(self):
        _replace_sheet("BigBikeChat.xlsx", "Chat Messages", [
            ["Message ID", "Member ID", "Member Name", "Message", "Sent At"],
            ["MSG0001", "MEM-2", "Other Member", "Hello", "2026-01-01 10:00:00"],
            ["MSG0002", "MEM-1", "Test Admin", "Hi", "2026-01-01 10:01:00"],
        ])
        _replace_sheet("BigBikeChatReadReceipts.xlsx", "Chat Read Receipts", [
            ["Member ID", "Last Read Message ID"],
            ["MEM-1", "MSG0000"],
        ])
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Member"
            session["member_id"] = "MEM-1"

        self.assertEqual(client.get("/chat/unread").json["count"], 1)
        self.assertEqual(client.get("/chat").status_code, 200)
        self.assertEqual(client.get("/chat/unread").json["count"], 0)

        _sheets["BigBikeChat.xlsx"][1].append(
            ["MSG0003", "MEM-2", "Other Member", "Again", "2026-01-01 10:02:00"]
        )
        self.assertEqual(client.get("/chat/unread").json["count"], 1)
        self.assertEqual(client.get("/chat/messages").status_code, 200)
        self.assertEqual(client.get("/chat/unread").json["count"], 0)

    def test_merch_badge_ignores_existing_items_and_clears_when_page_is_opened(self):
        baseline = datetime.now().isoformat(timespec="microseconds")
        next_upload = (datetime.fromisoformat(baseline) + timedelta(seconds=1)).isoformat(timespec="microseconds")
        _replace_sheet("BigBikeMerchandise.xlsx", "Merchandise", [
            [
                "Merch ID", "Name", "Description", "Price", "Photo", "Barcode",
                "Available", "Created Date", "Status", "Available Date",
            ],
            ["MCH0001", "Existing item", "", "100", "", "", "Yes", baseline, "Available", ""],
        ])
        _replace_sheet("BigBikeMerchReadReceipts.xlsx", "Merchandise Read Receipts", [
            ["Member ID", "Last Read Created At"],
        ])
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Member"
            session["member_id"] = "MEM-1"

        self.assertEqual(client.get("/merch/unread").json["count"], 0)
        _sheets["BigBikeMerchandise.xlsx"][1].append([
            "MCH0002", "New item", "", "100", "", "", "Yes", next_upload, "Available", "",
        ])
        self.assertEqual(client.get("/merch/unread").json["count"], 1)
        self.assertEqual(client.get("/merch").status_code, 200)
        self.assertEqual(client.get("/merch/unread").json["count"], 0)


if __name__ == "__main__":
    unittest.main()
