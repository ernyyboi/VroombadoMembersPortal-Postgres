import os
import sys
import unittest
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
    "BigBikeChat.xlsx": (
        "Chat Messages",
        [
            ["Message ID", "Member ID", "Member Name", "Message", "Sent At"],
            ["MSG0001", "MEM-2", "Other Member", "Welcome", "2026-01-01 10:00:00"],
        ],
    ),
    "BigBikeMerchandise.xlsx": (
        "Merchandise",
        [
            [
                "Merch ID", "Name", "Description", "Price", "Photo",
                "Barcode", "Available", "Created Date", "Status",
                "Available Date",
            ],
            ["MCH0001", "Old Shirt", "", 100, "", "", "Yes", "2026-01-01", "Available", ""],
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

    def test_notifications_track_new_chat_messages_and_merchandise_per_session(self):
        client = app.app.test_client()
        with client.session_transaction() as browser_session:
            browser_session["member_id"] = "MEM-1"
            browser_session["access_role"] = "Member"

        initial = client.get("/api/notifications").get_json()
        self.assertEqual(initial, {"chat_unread_count": 0, "merch_new_count": 0})

        _sheets["BigBikeChat.xlsx"][1].extend([
            ["MSG0002", "MEM-2", "Other Member", "New message", "2026-01-01 10:01:00"],
            ["MSG0003", "MEM-1", "Test Admin", "My message", "2026-01-01 10:02:00"],
        ])
        _sheets["BigBikeMerchandise.xlsx"][1].append(
            ["MCH0002", "New Shirt", "", 120, "", "", "Yes", "2026-01-02", "Available", ""]
        )

        unread = client.get("/api/notifications").get_json()
        self.assertEqual(unread, {"chat_unread_count": 1, "merch_new_count": 1})
        dashboard = client.get("/")
        self.assertEqual(dashboard.status_code, 200)
        self.assertIn(b'id="chatNotification" aria-label="1 unread chat messages"', dashboard.data)
        self.assertIn(b'id="merchNotification" aria-label="1 new merchandise items"', dashboard.data)
        chat_read = client.get("/api/notifications?active=chat").get_json()
        self.assertEqual(chat_read, {"chat_unread_count": 0, "merch_new_count": 1})
        merch_read = client.get("/api/notifications?active=merch").get_json()
        self.assertEqual(merch_read, {"chat_unread_count": 0, "merch_new_count": 0})


if __name__ == "__main__":
    unittest.main()
