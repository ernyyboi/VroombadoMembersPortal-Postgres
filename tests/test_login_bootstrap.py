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
app.get_setting = lambda key, default=None: default
app.set_setting = lambda key, value: None


class LoginBootstrapTests(unittest.TestCase):
    def test_dashboard_layout_is_shared_and_admin_only(self):
        stored_settings = {}
        original_get_setting = app.get_setting
        original_set_setting = app.set_setting
        app.get_setting = lambda key, default=None: stored_settings.get(key, default)
        app.set_setting = lambda key, value: stored_settings.__setitem__(key, value)
        self.addCleanup(setattr, app, "get_setting", original_get_setting)
        self.addCleanup(setattr, app, "set_setting", original_set_setting)

        layout = {
            "order": list(reversed(app.DASHBOARD_PANEL_IDS)),
            "hidden": ["birthdays", "schedule"],
        }
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Admin"
            session["member_id"] = "MEM-1"

        response = client.post("/dashboard/layout", json=layout)

        self.assertEqual(response.status_code, 200)
        self.assertEqual(stored_settings["dashboard_layout"], layout)
        self.assertEqual(response.json["layout"], layout)
        dashboard_response = client.get("/dashboard")
        dashboard_html = dashboard_response.get_data(as_text=True)
        self.assertIn('data-dashboard-panel="birthdays" style="order:0" hidden', dashboard_html)
        self.assertIn('data-dashboard-panel="announcements" style="order:1"', dashboard_html)
        self.assertIn('data-dashboard-panel="schedule" style="order:2"', dashboard_html)

        member_client = app.app.test_client()
        with member_client.session_transaction() as session:
            session["access_role"] = "Member"
            session["member_id"] = "MEM-2"
        denied = member_client.post("/dashboard/layout", json=layout)
        self.assertEqual(denied.status_code, 403)

        invalid = client.post("/dashboard/layout", json={"order": [["invalid"]], "hidden": []})
        self.assertEqual(invalid.status_code, 400)

    def test_announcements_expire_after_30_days(self):
        now = datetime(2026, 12, 16, 12, 0)
        recent = ["ANN-1", "Admin", "Recent", "Message", "2026-11-17 12:00 PM"]
        at_cutoff = ["ANN-2", "Admin", "Cutoff", "Message", "2026-11-16 12:00 PM"]
        expired = ["ANN-3", "Admin", "Expired", "Message", "2026-11-16 11:59 AM"]
        malformed = ["ANN-4", "Admin", "Invalid", "Message", "not a date"]

        self.assertTrue(app.announcement_is_recent(recent, now))
        self.assertTrue(app.announcement_is_recent(at_cutoff, now))
        self.assertFalse(app.announcement_is_recent(expired, now))
        self.assertFalse(app.announcement_is_recent(malformed, now))

    def test_dashboard_hides_announcements_older_than_30_days(self):
        now = datetime.now()
        announcement_sheet = _sheets["BigBikeAnnouncements.xlsx"]
        self.addCleanup(_sheets.__setitem__, "BigBikeAnnouncements.xlsx", announcement_sheet)
        _replace_sheet("BigBikeAnnouncements.xlsx", "Announcements", [
            ["Announcement ID", "Posted By", "Title", "Message", "Posted At"],
            ["ANN-RECENT", "Admin", "Recent notice", "Visible message",
             now.strftime("%Y-%m-%d %I:%M %p")],
            ["ANN-EXPIRED", "Admin", "Old notice", "Hidden message",
             (now - timedelta(days=31)).strftime("%Y-%m-%d %I:%M %p")],
        ])
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Admin"
            session["member_id"] = "MEM-1"

        response = client.get("/dashboard")

        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("Recent notice", html)
        self.assertNotIn("Old notice", html)

    def test_dashboard_hides_events_more_than_three_days_past(self):
        today = datetime.now().date()
        event_sheet = _sheets["BigBikeEvents.xlsx"]
        self.addCleanup(_sheets.__setitem__, "BigBikeEvents.xlsx", event_sheet)
        _replace_sheet("BigBikeEvents.xlsx", "Events", [
            [
                "Event ID", "Event Name", "Event Date", "Start Time", "Meeting Point",
                "Destination", "Route", "Marshal", "Capacity", "Weather", "Description",
                "Status", "Event Type", "Event Progress",
            ],
            ["EV-RECENT", "Recent past event", (today - timedelta(days=3)).isoformat(),
             "", "", "", "", "", "", "", "", "Completed", "", ""],
            ["EV-OLD", "Expired past event", (today - timedelta(days=4)).isoformat(),
             "", "", "", "", "", "", "", "", "Completed", "", ""],
            ["EV-FUTURE", "Upcoming future event", (today + timedelta(days=2)).isoformat(),
             "", "", "", "", "", "", "", "", "Scheduled", "", ""],
            ["EV-CANCELLED", "Cancelled event", today.isoformat(),
             "", "", "", "", "", "", "", "", "Cancelled", "", ""],
        ])
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Admin"
            session["member_id"] = "MEM-1"

        response = client.get("/dashboard")

        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("Recent past event", html)
        self.assertIn("Upcoming future event", html)
        self.assertNotIn("Expired past event", html)
        self.assertNotIn("Cancelled event", html)

    def test_president_and_founder_roles_receive_admin_access(self):
        self.assertEqual(app.member_role_to_access_role("President"), "Admin")
        self.assertEqual(app.member_role_to_access_role("Founder"), "Admin")

    def test_dashboard_shows_only_president_founder_and_admin_in_hierarchy(self):
        member_sheet = _sheets["BigBikeMembers.xlsx"]
        self.addCleanup(_sheets.__setitem__, "BigBikeMembers.xlsx", member_sheet)
        _replace_sheet("BigBikeMembers.xlsx", "Members", [
            member_sheet[1][0],
            ["MEM-P", "President Person", "", "", "", "", "", "", "", "Active",
             "", "", "", "", "", "", "", "", "", "", "President"],
            ["MEM-F", "Founder Person", "", "", "", "", "", "", "", "Active",
             "", "", "", "", "", "", "", "", "", "", "Founder"],
            ["MEM-A", "Admin Person", "", "", "", "", "", "", "", "Active",
             "", "", "", "", "", "", "", "", "", "", "Admin"],
            ["MEM-SA", "Super Admin Person", "", "", "", "", "", "", "", "Active",
             "", "", "", "", "", "", "", "", "", "", "Super Admin"],
        ])
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Admin"
            session["member_id"] = "MEM-A"

        response = client.get("/dashboard")
        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        hierarchy = html.split('<ol class="role-hierarchy">', 1)[1].split("</ol>", 1)[0]
        self.assertLess(hierarchy.index("President Person"), hierarchy.index("Founder Person"))
        self.assertLess(hierarchy.index("Founder Person"), hierarchy.index("Admin Person"))
        self.assertNotIn("Super Admin Person", html)
        self.assertNotIn("Super Admin</h3>", html)

    def test_administration_includes_founder_with_stale_member_access_role(self):
        member_sheet = _sheets["BigBikeMembers.xlsx"]
        account_sheet = _sheets["BigBikeAccounts.xlsx"]
        self.addCleanup(_sheets.__setitem__, "BigBikeMembers.xlsx", member_sheet)
        self.addCleanup(_sheets.__setitem__, "BigBikeAccounts.xlsx", account_sheet)
        _replace_sheet("BigBikeMembers.xlsx", "Members", [
            member_sheet[1][0],
            ["MEM-F", "Founder User", "", "", "", "", "", "", "", "Active",
             "", "", "", "", "", "", "", "", "", "", "Founder"],
        ])
        _replace_sheet("BigBikeAccounts.xlsx", "Accounts", [
            account_sheet[1][0],
            ["MEM-F", "founder-login", generate_password_hash("password"),
             "Member", "Yes", "No"],
        ])
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Admin"
            session["member_id"] = "MEM-1"

        response = client.get("/administration")
        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("Founder User", html)
        self.assertIn("<td>Founder</td>", html)

    def test_administration_lists_founder_without_account_record(self):
        member_sheet = _sheets["BigBikeMembers.xlsx"]
        account_sheet = _sheets["BigBikeAccounts.xlsx"]
        self.addCleanup(_sheets.__setitem__, "BigBikeMembers.xlsx", member_sheet)
        self.addCleanup(_sheets.__setitem__, "BigBikeAccounts.xlsx", account_sheet)
        _replace_sheet("BigBikeMembers.xlsx", "Members", [
            member_sheet[1][0],
            ["MEM-F", "Founder Without Account", "", "", "", "", "", "", "", "Active",
             "", "", "", "", "", "", "", "", "", "", "Founder"],
        ])
        _replace_sheet("BigBikeAccounts.xlsx", "Accounts", [account_sheet[1][0]])
        client = app.app.test_client()
        with client.session_transaction() as session:
            session["access_role"] = "Admin"
            session["member_id"] = "MEM-1"

        response = client.get("/administration")
        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("Founder Without Account", html)
        self.assertIn("<td>No account</td>", html)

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
