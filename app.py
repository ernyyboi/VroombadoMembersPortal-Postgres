from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, send_from_directory, jsonify, abort
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.exceptions import NotFound
from itsdangerous import BadSignature, URLSafeSerializer
from functools import wraps
from openpyxl import Workbook as ExcelWorkbook
from postgres_xlsx import ensure_sheet, get_setting, initialize_database, load_workbook, set_setting
from datetime import datetime, date, timedelta
from pathlib import Path
from werkzeug.utils import secure_filename
from better_profanity import profanity
import uuid
import os
import base64
import io
import json
import qrcode
import smtplib
import secrets
import string
import re
import hashlib
import time
from email.message import EmailMessage
from PIL import Image, ImageOps, UnidentifiedImageError
from controllers.webservice import api
from creator_photos import fetch_creator_photo, fetch_creator_profile_name, fetch_creator_username, username_from_url, valid_photo_url, validate_creator_url
try:
    import cloudinary
    from cloudinary import uploader as cloudinary_uploader
except ImportError:
    cloudinary = None
    cloudinary_uploader = None

profanity.add_censor_words([
    "gago", "gaga", "g*go", "tanga", "tangina", "tang ina", "taena", "tae na",
    "putangina", "putang ina", "putang ina mo", "putanginamo", "p*tang ina",
    "puta", "putang", "pucha", "puchang", "punyeta", "pakyu", "pak you",
    "kupal", "ulol", "bobo", "buwisit", "bwisit", "leche", "lintik", "hinayupak",
    "siraulo", "anak ng puta", "anak ng putangina", "walang hiya",
])

BASE_DIR = os.environ.get('BIGBIKE_APP_DIR', str(Path(__file__).resolve().parent))
MEMBER_DB = str(Path(BASE_DIR) / "BigBikeMembers.xlsx")
EVENT_DB = str(Path(BASE_DIR) / "BigBikeEvents.xlsx")
ATTENDANCE_DB = str(Path(BASE_DIR) / "BigBikeAttendance.xlsx")
ACCOUNT_DB = str(Path(BASE_DIR) / "BigBikeAccounts.xlsx")
MERCH_DB = str(Path(BASE_DIR) / "BigBikeMerchandise.xlsx")
MERCH_READ_DB = str(Path(BASE_DIR) / "BigBikeMerchReadReceipts.xlsx")
MERCH_PAYMENT_DB = str(Path(BASE_DIR) / "BigBikeMerchPayments.xlsx")
CHAT_DB = str(Path(BASE_DIR) / "BigBikeChat.xlsx")
CHAT_READ_DB = str(Path(BASE_DIR) / "BigBikeChatReadReceipts.xlsx")
ANNOUNCEMENT_DB = str(Path(BASE_DIR) / "BigBikeAnnouncements.xlsx")
CREATOR_DB = str(Path(BASE_DIR) / "BigBikeContentCreators.xlsx")

def member_role_to_access_role(member_role):
    role = str(member_role or "").strip()
    if role in ("Admin", "President", "Founder"):
        return "Admin"
    if role == "Super Admin":
        return "Super Admin"
    return "Member"

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY")
if not app.secret_key:
    raise RuntimeError("SECRET_KEY must be configured.")
_cloudinary_credentials = {
    "cloud_name": os.environ.get("CLOUDINARY_CLOUD_NAME", "").strip(),
    "api_key": os.environ.get("CLOUDINARY_API_KEY", "").strip(),
    "api_secret": os.environ.get("CLOUDINARY_API_SECRET", "").strip(),
}
CLOUDINARY_ENABLED = any(_cloudinary_credentials.values())
if CLOUDINARY_ENABLED:
    if not all(_cloudinary_credentials.values()):
        raise RuntimeError("Set CLOUDINARY_CLOUD_NAME, CLOUDINARY_API_KEY, and CLOUDINARY_API_SECRET together.")
    if cloudinary is None or cloudinary_uploader is None:
        raise RuntimeError("Install the cloudinary package to enable Cloudinary uploads.")
    cloudinary.config(**_cloudinary_credentials, secure=True)
app.register_blueprint(api)

MEMBER_HEADERS = [
    "Member ID", "Full Name", "Nickname", "Gender", "Birth Date", "Address",
    "Phone", "Email", "Emergency Contact", "Status", "Bike Model", "Plate Number",
    "Join Date", "Notes", "OR Expiration", "OR Number", "Renewal Date",
    "License Expiration", "License Renewal Date", "Photo", "Role",
    "Content Creator", "Facebook URL", "Instagram URL", "TikTok URL",
    "Facebook Photo URL", "Instagram Photo URL", "TikTok Photo URL",
    "Facebook Username", "Instagram Username", "TikTok Username",
    "Facebook Profile Name", "Instagram Profile Name", "TikTok Profile Name"
]
EVENT_HEADERS = [
    "Event ID", "Event Name", "Event Date", "Start Time", "Meeting Point",
    "Destination", "Route", "Marshal", "Capacity", "Weather", "Description", "Status",
    "Event Type", "Event Progress"
]
ATTENDANCE_HEADERS = [
    "Event ID", "Event Name", "Member ID", "Member Name", "Attendance",
    "Arrival Time", "Remarks"
]
ACCOUNT_HEADERS = ["Member ID", "Username", "Password Hash", "Access Role", "Active", "Must Change Password"]
MERCH_HEADERS = ["Merch ID", "Name", "Description", "Price", "Photo", "Barcode", "Available", "Created Date", "Status", "Available Date"]
MERCH_READ_HEADERS = ["Member ID", "Last Read Created At"]
MERCH_PAYMENT_HEADERS = ["Payment ID", "Member ID", "Member Name", "Merch ID", "Merch Name", "Quantity", "Total Amount", "Payment Method", "Payment Status", "Proof Photo", "Reference Number", "Payment Date", "Verified By"]
CHAT_HEADERS = ["Message ID", "Member ID", "Member Name", "Message", "Sent At"]
CHAT_READ_HEADERS = ["Member ID", "Last Read Message ID"]
ONLINE_PRESENCE_SECONDS = 90
ANNOUNCEMENT_HEADERS = ["Announcement ID", "Posted By", "Title", "Message", "Posted At"]
CREATOR_HEADERS = ["Creator ID", "Name", "Platform", "URL", "Photo URL", "Username", "Profile Name"]
MEMBER_CREATOR_PLATFORMS = {
    "Facebook": (22, 25, "facebook_url"),
    "Instagram": (23, 26, "instagram_url"),
    "TikTok": (24, 27, "tiktok_url"),
}
DASHBOARD_PANEL_IDS = (
    "stats", "recent-members", "hierarchy", "expiration-warnings",
    "schedule", "announcements", "birthdays",
)


def normalize_dashboard_layout(value):
    default_layout = {"order": list(DASHBOARD_PANEL_IDS), "hidden": []}
    if not isinstance(value, dict):
        return default_layout
    order = value.get("order")
    hidden = value.get("hidden")
    if (
        not isinstance(order, list)
        or len(order) != len(DASHBOARD_PANEL_IDS)
        or any(not isinstance(panel_id, str) for panel_id in order)
        or set(order) != set(DASHBOARD_PANEL_IDS)
        or not isinstance(hidden, list)
        or any(panel_id not in DASHBOARD_PANEL_IDS for panel_id in hidden)
    ):
        return default_layout
    return {"order": order, "hidden": list(dict.fromkeys(hidden))}


ALLOWED_PHOTO_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}
MEDIA_DIRS = {
    folder: Path(BASE_DIR) / folder
    for folder in ("member_photos", "merch_qr", "payment_proofs", "qr_codes", "system_branding")
}
LEGACY_MEDIA_DIRS = {
    folder: Path(BASE_DIR) / "static" / folder
    for folder in MEDIA_DIRS
}
PHOTO_DIR = MEDIA_DIRS["member_photos"]
MERCH_QR_DIR = MEDIA_DIRS["merch_qr"]
MERCH_PROOF_DIR = MEDIA_DIRS["payment_proofs"]
QR_DIR = MEDIA_DIRS["qr_codes"]
BRANDING_DIR = MEDIA_DIRS["system_branding"]
BRANDING_SETTINGS_PATH = Path(BASE_DIR) / "system_branding.json"
for media_dir in MEDIA_DIRS.values():
    media_dir.mkdir(parents=True, exist_ok=True)
app.config["MAX_CONTENT_LENGTH"] = 8 * 1024 * 1024

DEFAULT_BRANDING = {
    "system_name": "BigBike Group",
    "login_logo": "",
    "sidebar_logo": "",
}


def upload_image_to_cloudinary(source, folder, public_id):
    """Return a hosted image URL, None if Cloudinary is disabled, or an empty string on failure."""
    if not CLOUDINARY_ENABLED:
        return None
    try:
        result = cloudinary_uploader.upload(
            source,
            folder=folder,
            public_id=public_id,
            resource_type="image",
            overwrite=False,
        )
        return str(result.get("secure_url") or "")
    except Exception:
        app.logger.exception("Cloudinary image upload failed for folder %s", folder)
        return ""


def read_branding_settings():
    """Branding lives in PostgreSQL so it survives deployments; the JSON file is a legacy fallback."""
    stored = get_setting("system_branding", None)
    if isinstance(stored, dict):
        return {**DEFAULT_BRANDING, **stored}
    try:
        with BRANDING_SETTINGS_PATH.open("r", encoding="utf-8") as settings_file:
            settings = json.load(settings_file)
        return {**DEFAULT_BRANDING, **settings}
    except (OSError, json.JSONDecodeError, TypeError):
        return DEFAULT_BRANDING.copy()


def save_branding_logo(upload):
    if not upload or not upload.filename:
        return ""
    try:
        image = Image.open(upload.stream)
        if image.format not in {"PNG", "JPEG", "WEBP"}:
            return ""
        image.verify()
        upload.stream.seek(0)
        image = ImageOps.exif_transpose(Image.open(upload.stream)).convert("RGBA")
        image.thumbnail((1600, 1600))
        filename = f"{uuid.uuid4().hex}.png"
        buffer = io.BytesIO()
        image.save(buffer, format="PNG", optimize=True)
        buffer.seek(0)
        cloudinary_url = upload_image_to_cloudinary(buffer, "system_branding", filename.rsplit(".", 1)[0])
        if cloudinary_url is not None:
            return cloudinary_url
        # No Cloudinary: embed a compact logo in PostgreSQL so it survives deployments.
        image.thumbnail((600, 600))
        compact = io.BytesIO()
        image.save(compact, format="PNG", optimize=True)
        return "data:image/png;base64," + base64.b64encode(compact.getvalue()).decode("ascii")
    except (OSError, ValueError, UnidentifiedImageError, Image.DecompressionBombError):
        return ""


DEFAULT_THEME_COLORS = {"accent": "#b91c1c", "sidebar": "#171717"}


def valid_theme_color(color):
    if not isinstance(color, str) or not re.fullmatch(r"#[0-9a-fA-F]{6}", color):
        return False
    channels = [int(color[index:index + 2], 16) / 255 for index in (1, 3, 5)]
    linear = [value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4 for value in channels]
    luminance = sum(value * weight for value, weight in zip(linear, (0.2126, 0.7152, 0.0722)))
    return 1.05 / (luminance + 0.05) >= 4.5


def get_branding_theme():
    """Use shared, contrast-checked settings; existing logos do not change colors."""
    stored = get_setting("portal_theme_colors", {})
    if not isinstance(stored, dict):
        stored = {}
    colors = {key: stored.get(key, default) if valid_theme_color(stored.get(key, default)) else default
              for key, default in DEFAULT_THEME_COLORS.items()}
    accent, sidebar = colors["accent"], colors["sidebar"]

    def blend(color, target, amount):
        return "#" + "".join(f"{round(int(color[i:i + 2], 16) * (1 - amount) + target * amount):02x}" for i in (1, 3, 5))

    return {"blue": accent, "navy": sidebar, "orange": accent,
            "bg": "#f6f6f6", "line": "#dedede", "nav_hover": blend(sidebar, 255, .16),
            "blue_soft": blend(accent, 255, .92), "dark_link": blend(accent, 255, .65)}


def ensure_workbooks():
    initialize_database()
    workbook_sheets = (
        (MEMBER_DB, "Members", MEMBER_HEADERS),
        (EVENT_DB, "Events", EVENT_HEADERS),
        (ATTENDANCE_DB, "Attendance", ATTENDANCE_HEADERS),
        (ACCOUNT_DB, "Accounts", ACCOUNT_HEADERS),
        (MERCH_DB, "Merchandise", MERCH_HEADERS),
        (MERCH_READ_DB, "Merchandise Read Receipts", MERCH_READ_HEADERS),
        (MERCH_PAYMENT_DB, "Merch Payments", MERCH_PAYMENT_HEADERS),
        (CHAT_DB, "Chat Messages", CHAT_HEADERS),
        (CHAT_READ_DB, "Chat Read Receipts", CHAT_READ_HEADERS),
        (ANNOUNCEMENT_DB, "Announcements", ANNOUNCEMENT_HEADERS),
        (CREATOR_DB, "Content Creators", CREATOR_HEADERS),
    )
    for file_name, sheet_name, headers in workbook_sheets:
        ensure_sheet(file_name, sheet_name, headers)

    for file_name, sheet_name, headers in workbook_sheets:
        wb = load_workbook(file_name)
        ws = wb[sheet_name]
        for column, header in enumerate(headers, start=1):
            if str(ws.cell(1, column).value or "") != header:
                ws.cell(1, column).value = header
        wb.save(file_name)
        wb.close()

    wb = load_workbook(MEMBER_DB, read_only=True)
    member_ws = wb["Members"]
    members = list(member_ws.iter_rows(min_row=2, values_only=True))
    wb.close()

    wb = load_workbook(ACCOUNT_DB)
    ws = wb["Accounts"]
    for member_row in members:
        member_id = str(member_row[0] or "").strip()
        if not member_id:
            continue
        member_role = str(member_row[20] or "Member") if len(member_row) > 20 else "Member"
        access_role = member_role_to_access_role(member_role)
        account_row = next(
            (
                row_number
                for row_number in range(2, ws.max_row + 1)
                if str(ws.cell(row_number, 1).value or "").casefold() == member_id.casefold()
            ),
            None,
        )
        if account_row is None:
            ws.append([
                member_id, member_id, generate_password_hash(member_id),
                access_role, "Yes", "Yes",
            ])
            continue

        if not str(ws.cell(account_row, 3).value or ""):
            ws.cell(account_row, 3).value = generate_password_hash(member_id)
            ws.cell(account_row, 6).value = "Yes"
        ws.cell(account_row, 4).value = access_role
        if not str(ws.cell(account_row, 5).value or ""):
            ws.cell(account_row, 5).value = "Yes"
    wb.save(ACCOUNT_DB)
    wb.close()

    admin_id = os.environ.get("BOOTSTRAP_ADMIN_ID", "").strip()
    admin_password = os.environ.get("BOOTSTRAP_ADMIN_PASSWORD", "")
    if bool(admin_id) != bool(admin_password):
        raise RuntimeError("Set both BOOTSTRAP_ADMIN_ID and BOOTSTRAP_ADMIN_PASSWORD.")
    if admin_id:
        wb = load_workbook(ACCOUNT_DB)
        ws = wb["Accounts"]
        existing = next(
            (
                row_number
                for row_number in range(2, ws.max_row + 1)
                if admin_id.casefold() in {
                    str(ws.cell(row_number, 1).value or "").casefold(),
                    str(ws.cell(row_number, 2).value or "").casefold(),
                }
            ),
            None,
        )
        if existing is None:
            ws.append([
                admin_id, admin_id, generate_password_hash(admin_password),
                "Super Admin", "Yes", "No",
            ])
            member_id = admin_id
        else:
            ws.cell(existing, 3).value = generate_password_hash(admin_password)
            ws.cell(existing, 4).value = "Super Admin"
            ws.cell(existing, 5).value = "Yes"
            ws.cell(existing, 6).value = "No"
            member_id = str(ws.cell(existing, 1).value or "").strip()
        wb.save(ACCOUNT_DB)
        wb.close()
        member_wb = load_workbook(MEMBER_DB)
        member_ws = member_wb["Members"]
        for row_number in range(2, member_ws.max_row + 1):
            if str(member_ws.cell(row_number, 1).value or "").casefold() == member_id.casefold():
                member_ws.cell(row_number, 21).value = "Super Admin"
                member_wb.save(MEMBER_DB)
                break
        member_wb.close()


def next_member_id():
    wb = load_workbook(MEMBER_DB)
    ws = wb["Members"]
    year = datetime.now().strftime("%Y")
    largest = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        member_id = str(row[0] or "")
        if member_id.startswith("VMC-" + year + "-"):
            suffix = member_id.rsplit("-", 1)[-1]  # after VMC-YYYY-
            if suffix.isdigit():
                largest = max(largest, int(suffix))

    return f"VMC-{year}-{largest + 1:04d}"


def next_event_id():
    wb = load_workbook(EVENT_DB)
    ws = wb["Events"]
    largest = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        event_id = str(row[0] or "")
        if event_id.startswith("EV"):
            suffix = event_id[2:]
            if suffix.isdigit():
                largest = max(largest, int(suffix))

    return f"EV{largest + 1:04d}"


def next_merch_id():
    wb = load_workbook(MERCH_DB, read_only=True)
    ws = wb["Merchandise"]
    largest = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        value = str(row[0] or "")
        if value.startswith("MCH") and value[3:].isdigit():
            largest = max(largest, int(value[3:]))
    wb.close()
    return f"MCH{largest + 1:04d}"


def next_payment_id():
    wb = load_workbook(MERCH_PAYMENT_DB, read_only=True)
    ws = wb["Merch Payments"]
    largest = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        value = str(row[0] or "")
        if value.startswith("PAY") and value[3:].isdigit():
            largest = max(largest, int(value[3:]))
    wb.close()
    return f"PAY{largest + 1:04d}"


def read_members():
    wb = load_workbook(MEMBER_DB, read_only=True)
    ws = wb["Members"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    normalized = []
    for row in rows:
        if any(value not in (None, "") for value in row):
            row = list(row)
            if len(row) < len(MEMBER_HEADERS):
                row.extend([""] * (len(MEMBER_HEADERS) - len(row)))
            normalized.append(tuple(row))
    return normalized


def read_events():
    wb = load_workbook(EVENT_DB, read_only=True)
    ws = wb["Events"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    rows = [row for row in rows if any(value not in (None, "") for value in row)]

    def sort_key(row):
        value = str(row[2] or "")
        try:
            return datetime.strptime(value, "%Y-%m-%d")
        except ValueError:
            return datetime.max

    normalized_events = []
    for row in rows:
        row = list(row)
        if len(row) < 14:
            row.extend([""] * (14 - len(row)))
        try:
            row[13] = max(0, min(100, int(row[13] or 0)))
        except (ValueError, TypeError):
            row[13] = 0
        normalized_events.append(tuple(row))
    rows = normalized_events

    return sorted(rows, key=sort_key)


def get_event(event_id):
    for event in read_events():
        if str(event[0]) == event_id:
            return event
    return None


def read_attendance(event_id):
    wb = load_workbook(ATTENDANCE_DB, read_only=True)
    ws = wb["Attendance"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    return [row for row in rows if str(row[0] or "") == event_id]


def save_member_photo(member_id, upload):
    if not upload or not upload.filename:
        return ""
    filename = secure_filename(upload.filename)
    extension = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""
    if extension not in ALLOWED_PHOTO_EXTENSIONS:
        return ""
    unique_name = f"{member_id}_{uuid.uuid4().hex}.{extension}"
    cloudinary_url = upload_image_to_cloudinary(
        upload.stream, "member_photos", Path(unique_name).stem
    )
    if cloudinary_url is not None:
        return cloudinary_url
    upload.save(PHOTO_DIR / unique_name)
    return f"/static/member_photos/{unique_name}"


def save_cropped_photo(member_id, data_url):
    if not data_url or not data_url.startswith("data:image"):
        return ""
    try:
        payload = data_url.split(",", 1)[1]
        image_bytes = base64.b64decode(payload, validate=True)
        image = Image.open(io.BytesIO(image_bytes))
        image.verify()
        image = ImageOps.exif_transpose(Image.open(io.BytesIO(image_bytes))).convert("RGB")
        image.thumbnail((1600, 1600))
        filename = f"{member_id}_{uuid.uuid4().hex}.jpg"
        buffer = io.BytesIO()
        image.save(buffer, format="JPEG", quality=90, optimize=True)
        buffer.seek(0)
        cloudinary_url = upload_image_to_cloudinary(
            buffer, "member_photos", Path(filename).stem
        )
        if cloudinary_url is not None:
            return cloudinary_url
        (PHOTO_DIR / filename).write_bytes(buffer.getvalue())
        return f"/static/member_photos/{filename}"
    except (OSError, ValueError, UnidentifiedImageError, Image.DecompressionBombError):
        return ""


def parse_expiration(value):
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%m/%d/%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def announcement_is_recent(row, now=None):
    if len(row) <= 4 or not row[4]:
        return False

    posted_value = row[4]
    if isinstance(posted_value, datetime):
        posted_at = posted_value
    elif isinstance(posted_value, date):
        posted_at = datetime.combine(posted_value, datetime.min.time())
    else:
        posted_text = str(posted_value).strip()
        try:
            posted_at = datetime.strptime(posted_text, "%Y-%m-%d %I:%M %p")
        except ValueError:
            try:
                posted_at = datetime.fromisoformat(posted_text)
            except ValueError:
                return False

    reference_time = now or datetime.now()
    if posted_at.tzinfo is not None:
        posted_at = posted_at.astimezone().replace(tzinfo=None)
    if reference_time.tzinfo is not None:
        reference_time = reference_time.astimezone().replace(tzinfo=None)
    return posted_at >= reference_time - timedelta(days=30)


def president_is_assigned():
    wb = load_workbook(MEMBER_DB, read_only=True)
    ws = wb["Members"]
    assigned = False
    for row in ws.iter_rows(min_row=2, values_only=True):
        if len(row) > 20 and str(row[20] or "").strip() == "President":
            assigned = True
            break
    wb.close()
    return assigned


def read_accounts():
    wb = load_workbook(ACCOUNT_DB, read_only=True)
    ws = wb["Accounts"]
    rows = [row for row in ws.iter_rows(min_row=2, values_only=True) if any(row)]
    wb.close()
    return rows


@app.context_processor
def inject_logged_in_user_name():
    member_id = str(session.get("member_id") or "").strip()
    if member_id:
        for row in read_members():
            if str(row[0] or "").strip() == member_id:
                full_name = str(row[1] or "").strip()
                photo = str(row[19] or "").strip() if len(row) > 19 else ""
                return {
                    "logged_in_user_name": full_name or str(session.get("username") or member_id),
                    "logged_in_user_photo": photo,
                }

    return {
        "logged_in_user_name": str(session.get("username") or member_id),
        "logged_in_user_photo": "",
    }


@app.context_processor
def inject_system_branding():
    return {
        "system_branding": read_branding_settings(),
        "system_theme": get_branding_theme(),
    }


@app.route("/media/<folder>/<path:filename>")
@app.route("/static/<folder>/<path:filename>")
def serve_uploaded_media(folder, filename):
    media_dir = MEDIA_DIRS.get(folder)
    if media_dir is None:
        abort(404)
    try:
        return send_from_directory(media_dir, filename)
    except NotFound:
        return send_from_directory(LEGACY_MEDIA_DIRS[folder], filename)


def get_account(username):
    for row in read_accounts():
        if str(row[0] or "").lower() == str(username or "").lower() or str(row[1] or "").lower() == str(username or "").lower():
            return row
    return None


def ensure_member_account(member_id):
    if not member_id:
        return

    member_role = "Member"
    if Path(MEMBER_DB).exists():
        member_wb = load_workbook(MEMBER_DB, read_only=True)
        member_ws = member_wb["Members"]
        for member_row in member_ws.iter_rows(min_row=2, values_only=True):
            if str(member_row[0] or "").upper() == member_id.upper():
                member_role = str(member_row[20] or "Member") if len(member_row) > 20 else "Member"
                break
        member_wb.close()

    access_role = member_role_to_access_role(member_role)

    wb = load_workbook(ACCOUNT_DB)
    ws = wb["Accounts"]
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "").upper() == member_id.upper():
            if member_id != "VMC-2026-0000":
                ws.cell(row_number, 2).value = member_id
                ws.cell(row_number, 4).value = access_role
                ws.cell(row_number, 5).value = "Yes"
            wb.save(ACCOUNT_DB)
            wb.close()
            return

    ws.append([member_id, member_id, "", access_role, "Yes", "No"])
    wb.save(ACCOUNT_DB)
    wb.close()


def sync_account_access_role(member_id, member_role):
    """Synchronize the member-sheet role to the account login access role."""
    access_role = member_role_to_access_role(member_role)
    wb = load_workbook(ACCOUNT_DB)
    ws = wb["Accounts"]
    found = False
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "").upper() == member_id.upper():
            ws.cell(row_number, 4).value = access_role
            ws.cell(row_number, 5).value = "Yes"
            found = True
            break
    if not found:
        ws.append([member_id, member_id, generate_password_hash(member_id), access_role, "Yes", "No"])
    wb.save(ACCOUNT_DB)
    wb.close()


def read_merchandise():
    wb = load_workbook(MERCH_DB, read_only=True)
    ws = wb["Merchandise"]
    rows = [row for row in ws.iter_rows(min_row=2, values_only=True) if any(row)]
    wb.close()
    return rows


def read_all_merchandise():
    wb = load_workbook(MERCH_DB, read_only=True)
    ws = wb["Merchandise"]
    rows = [row for row in ws.iter_rows(min_row=2, values_only=True) if any(row)]
    wb.close()
    return rows


def merchandise_created_at(value):
    if isinstance(value, datetime):
        created_at = value
    elif isinstance(value, date):
        created_at = datetime.combine(value, datetime.min.time())
    else:
        try:
            created_at = datetime.fromisoformat(str(value or ""))
        except (TypeError, ValueError):
            return datetime.min
    return created_at.replace(tzinfo=None)


def latest_merchandise_created_at():
    return max(
        (merchandise_created_at(row[7] if len(row) > 7 else "") for row in read_all_merchandise()),
        default=datetime.min,
    )


def mark_merchandise_read(member_id):
    if not member_id:
        return
    latest = latest_merchandise_created_at()
    wb = load_workbook(MERCH_READ_DB)
    ws = wb["Merchandise Read Receipts"]
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            ws.cell(row_number, 2).value = latest.isoformat(timespec="microseconds")
            wb.save(MERCH_READ_DB)
            wb.close()
            return
    ws.append([member_id, latest.isoformat(timespec="microseconds")])
    wb.save(MERCH_READ_DB)
    wb.close()


def count_unread_merchandise(member_id):
    if not member_id:
        return 0
    wb = load_workbook(MERCH_READ_DB, read_only=True)
    ws = wb["Merchandise Read Receipts"]
    last_read = None
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0] or "") == member_id:
            last_read = merchandise_created_at(row[1] if len(row) > 1 else "")
            break
    wb.close()

    if last_read is None:
        mark_merchandise_read(member_id)
        return 0

    return sum(
        1
        for row in read_all_merchandise()
        if merchandise_created_at(row[7] if len(row) > 7 else "") > last_read
    )


def read_merch_payments(member_id=None):
    wb = load_workbook(MERCH_PAYMENT_DB, read_only=True)
    ws = wb["Merch Payments"]
    rows = [row for row in ws.iter_rows(min_row=2, values_only=True) if any(row)]
    wb.close()
    if member_id:
        return [row for row in rows if str(row[1] or "") == member_id]
    return rows


def save_merch_image(upload, folder):
    if not upload or not upload.filename:
        return ""
    filename = secure_filename(upload.filename)
    extension = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""
    if extension not in ALLOWED_PHOTO_EXTENSIONS:
        return ""
    unique_name = f"{uuid.uuid4().hex}_{filename}"
    cloudinary_folder = "merch_qr" if folder == MERCH_QR_DIR else "payment_proofs"
    cloudinary_url = upload_image_to_cloudinary(
        upload.stream, cloudinary_folder, Path(unique_name).stem
    )
    if cloudinary_url is not None:
        return cloudinary_url
    upload.save(folder / unique_name)
    if folder == MERCH_QR_DIR:
        return f"/static/merch_qr/{unique_name}"
    return f"/static/payment_proofs/{unique_name}"


def make_qr_image(payload):
    buffer = io.BytesIO()
    qrcode.make(payload).save(buffer, format="PNG")
    buffer.seek(0)
    return buffer


def set_event_status(event_id, status):
    if status not in ("Open", "Scheduled", "Ongoing", "Completed", "Cancelled"):
        return False
    wb = load_workbook(EVENT_DB)
    ws = wb["Events"]
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == event_id:
            ws.cell(row_number, 12).value = status
            wb.save(EVENT_DB)
            wb.close()
            return True
    wb.close()
    return False


def count_event_attendees(event_id):
    wb = load_workbook(ATTENDANCE_DB, read_only=True)
    ws = wb["Attendance"]
    members = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0] or "") == event_id:
            status = str(row[4] or "").lower()
            if status in ("present", "late", "guest"):
                members.add(str(row[2] or ""))
    wb.close()
    return len(members)


ensure_workbooks()


@app.route("/dashboard/layout", methods=["POST"])
def save_dashboard_layout():
    if session.get("access_role") not in ("Admin", "Super Admin"):
        return jsonify({"error": "Only Admin and Super Admin can customize the dashboard."}), 403

    layout = request.get_json(silent=True)
    if not isinstance(layout, dict):
        return jsonify({"error": "A dashboard layout object is required."}), 400
    order = layout.get("order")
    hidden = layout.get("hidden")
    if (
        not isinstance(order, list)
        or len(order) != len(DASHBOARD_PANEL_IDS)
        or any(not isinstance(panel_id, str) for panel_id in order)
        or set(order) != set(DASHBOARD_PANEL_IDS)
        or not isinstance(hidden, list)
        or any(panel_id not in DASHBOARD_PANEL_IDS for panel_id in hidden)
    ):
        return jsonify({"error": "The dashboard layout contains invalid panels."}), 400

    saved_layout = {"order": order, "hidden": list(dict.fromkeys(hidden))}
    set_setting("dashboard_layout", saved_layout)
    return jsonify({"layout": saved_layout})


@app.route("/")
@app.route("/", methods=["GET", "POST"])
@app.route("/bigbike", methods=["GET", "POST"])
@app.route("/announcement", methods=["GET", "POST"])
@app.route("/dashboard", methods=["GET", "POST"])
def dashboard():
    if request.method == "POST":
        if session.get("access_role") not in ("Admin", "Super Admin"):
            flash("Only Admin and Super Admin can post announcements.", "danger")
            return redirect(url_for("dashboard"))

        title = request.form.get("title", "").strip()
        message = request.form.get("message", "").strip()
        if not title or not message:
            flash("Announcement title and message are required.", "danger")
            return redirect(url_for("dashboard"))

        wb = load_workbook(ANNOUNCEMENT_DB)
        ws = wb["Announcements"]
        announcement_id = "ANN-" + uuid.uuid4().hex[:12].upper()
        posted_by = session.get("username") or session.get("member_id") or "Admin"
        posted_at = datetime.now().strftime("%Y-%m-%d %I:%M %p")
        ws.append([announcement_id, posted_by, title, message, posted_at])
        wb.save(ANNOUNCEMENT_DB)
        wb.close()
        flash("Announcement posted successfully.", "success")
        return redirect(url_for("dashboard"))

    members = read_members()
    members = [row for row in members
               if str(row[20] or "Member") != "Super Admin"
               and str(row[0] or "") != "VMC-2026-0000"]
    role_hierarchy = [
        {
            "role": role,
            "members": [
                str(row[1] or "").strip()
                for row in members
                if len(row) > 20 and str(row[20] or "").strip() == role
                and str(row[1] or "").strip()
            ],
        }
        for role in ("President", "Founder", "Admin")
    ]
    events = read_events()
    active_members = sum(1 for row in members if str(row[9] or "").lower() == "active")
    upcoming = sum(1 for row in events if str(row[11] or "Scheduled").lower() in ("scheduled", "ongoing"))

    month_names = ["January", "February", "March", "April", "May", "June",
                   "July", "August", "September", "October", "November", "December"]
    today = date.today()
    current_month_birthdays = []
    for row in members:
        birth = parse_expiration(row[4])
        if birth and birth.month == today.month:
            current_month_birthdays.append({
                "name": str(row[1] or ""), "day": birth.day,
                "id": str(row[0] or ""), "photo": str(row[19] or "")
            })
    current_month_birthdays.sort(key=lambda item: (item["day"], item["name"]))

    wb = load_workbook(ANNOUNCEMENT_DB, read_only=True)
    ws = wb["Announcements"]
    announcement_rows = [row for row in ws.iter_rows(min_row=2, values_only=True) if any(row)]
    wb.close()
    current_announcements = [row for row in announcement_rows if announcement_is_recent(row)]
    announcements = list(reversed(current_announcements[-20:]))
    dashboard_layout = normalize_dashboard_layout(get_setting("dashboard_layout"))

    upcoming_events = []
    event_cutoff = today - timedelta(days=3)
    for row in events:
        event_date = parse_expiration(row[2])
        if event_date and event_date >= event_cutoff and str(row[11] or "Scheduled") != "Cancelled":
            upcoming_events.append(row)

    def event_schedule_sort_key(row):
        event_date = parse_expiration(row[2])
        date_order = -event_date.toordinal() if event_date < today else event_date.toordinal()
        return event_date < today, date_order, str(row[3] or "")

    upcoming_events = sorted(upcoming_events, key=event_schedule_sort_key)[:10]

    own_expirations = []
    if session.get("access_role") == "Member":
        member_id = session.get("member_id")
        for row in members:
            if str(row[0] or "") == member_id:
                for label, value, column_name in (
                    ("OR", row[14], "OR"),
                    ("License", row[17], "License")
                ):
                    expiration = parse_expiration(value)
                    if expiration:
                        days = (expiration - today).days
                        if days <= 30:
                            own_expirations.append({
                                "label": column_name,
                                "date": expiration.isoformat(),
                                "days": days,
                                "state": "Expired" if days < 0 else "Expiring Soon"
                            })
                    else:
                        own_expirations.append({"label": column_name, "date": "", "days": None,
                                                "state": "No Date"})
                break

    return render_template("dashboard.html", member_count=len(members), active_count=active_members,
                           event_count=len(events), upcoming_count=upcoming,
                           recent_members=members[-5:][::-1], upcoming_events=upcoming_events,
                           birthdays_by_month=current_month_birthdays,
                           current_month_name=month_names[today.month - 1],
                           month_names=month_names, announcements=announcements,
                           dashboard_layout=dashboard_layout,
                           own_expirations=own_expirations,
                           role_hierarchy=role_hierarchy,
                           can_post_announcements=session.get("access_role") in ("Admin", "Super Admin"))


@app.route("/members")
def members():
    query = request.args.get("q", "").strip().lower()
    rows = read_members()
    rows = [row for row in rows if str(row[20] or "Member") != "Super Admin" and str(row[0] or "") != "VMC-2026-0000"]
    if query:
        rows = [row for row in rows if query in " ".join(str(value or "") for value in row).lower()]

    member_rows = []
    today = date.today()
    for row in rows:
        or_expiration = str(row[14] or "")
        or_expiration_date = parse_expiration(row[14])
        or_expiration = or_expiration_date.isoformat() if or_expiration_date else ""
        progress = 0
        days_left = None
        expiration_state = "No Date"

        if or_expiration_date:
            days_left = (or_expiration_date - today).days
            if days_left < 0:
                progress = 0
                expiration_state = "Expired"
            else:
                progress = max(0, min(100, round((days_left / 365) * 100)))
                expiration_state = "Expiring Soon" if days_left <= 30 else "Valid"

        license_expiration = str(row[17] or "")
        license_expiration_date = parse_expiration(row[17])
        license_expiration = license_expiration_date.isoformat() if license_expiration_date else ""
        license_progress = 0
        license_days_left = None
        license_state = "No Date"

        if license_expiration_date:
            license_days_left = (license_expiration_date - today).days
            if license_days_left < 0:
                license_progress = 0
                license_state = "Expired"
            else:
                license_progress = max(0, min(100, round((license_days_left / 365) * 100)))
                license_state = "Expiring Soon" if license_days_left <= 30 else "Valid"

        member_rows.append({
            "id": row[0], "name": row[1], "nickname": row[2],
            "gender": row[3], "birth_date": row[4], "address": row[5],
            "phone": row[6], "email": row[7], "emergency_contact": row[8],
            "bike": row[10], "plate": row[11], "status": row[9],
            "join_date": row[12], "notes": row[13],
            "or_expiration": or_expiration,
            "or_number": str(row[15] or "") if len(row) > 15 else "",
            "renewal_date": str(row[16] or "") if len(row) > 16 else "",
            "license_expiration": license_expiration,
            "license_renewal_date": str(row[18] or "") if len(row) > 18 else "",
            "photo": str(row[19] or "") if len(row) > 19 else "",
            "role": str(row[20] or "Member") if len(row) > 20 else "Member",
            "license_progress": license_progress,
            "license_days_left": license_days_left,
            "license_state": license_state,
            "progress": progress,
            "days_left": days_left,
            "expiration_state": expiration_state
        })

    return render_template("members.html", members=member_rows, query=query,
                           is_admin=session.get("access_role") in ("Admin", "Super Admin"))


@app.route("/register", methods=["GET", "POST"])
def register():
    if session.get("access_role") not in ("Admin", "Super Admin"):
        flash("Only Admin and Super Admin can register members.", "danger")
        return redirect(url_for("dashboard") if session.get("access_role") else url_for("login"))

    if request.method == "POST":
        full_name = request.form.get("full_name", "").strip()
        phone = request.form.get("phone", "").strip()

        if not full_name or not phone:
            flash("Full name and phone number are required.", "danger")
            return redirect(url_for("register"))

        wb = load_workbook(MEMBER_DB)
        ws = wb["Members"]
        if ws.max_column < len(MEMBER_HEADERS) or str(ws.cell(1, len(MEMBER_HEADERS)).value or "") != "OR Expiration":
            for column, header in [(15, "OR Expiration"), (16, "OR Number"), (17, "Renewal Date"), (18, "License Expiration"), (19, "License Renewal Date")]:
                ws.cell(1, column).value = header
            wb.save(MEMBER_DB)

        member_id = next_member_id()
        photo_path = save_cropped_photo(member_id, request.form.get("cropped_photo", ""))
        if not photo_path:
            photo_path = save_member_photo(member_id, request.files.get("photo"))

        role = request.form.get("role", "Member").strip()
        allowed_roles = {"Member", "Admin", "President", "Founder"}
        if session.get("access_role") == "Super Admin":
            allowed_roles.add("Super Admin")
        if role not in allowed_roles:
            wb.close()
            flash("Only Super Admin can assign the Super Admin role.", "danger")
            return redirect(url_for("register"))

        ws.append([
            member_id, full_name, request.form.get("nickname", "").strip(),
            request.form.get("gender", ""), request.form.get("birth_date", ""),
            request.form.get("address", "").strip(), phone,
            request.form.get("email", "").strip(),
            request.form.get("emergency_contact", "").strip(),
            request.form.get("status", "Active"),
            request.form.get("bike_model", "").strip(),
            request.form.get("plate_number", "").strip(),
            date.today().isoformat(), request.form.get("notes", "").strip(),
            request.form.get("or_expiration", ""), "", "",
            request.form.get("license_expiration", ""), "",
            photo_path, role
        ])
        wb.save(MEMBER_DB)
        wb.close()
        ensure_member_account(member_id)
        sync_account_access_role(member_id, role)
        alphabet = string.ascii_letters + string.digits
        temporary_password = "".join(secrets.choice(alphabet) for _ in range(10))
        account_wb = load_workbook(ACCOUNT_DB)
        account_ws = account_wb["Accounts"]
        for row_number in range(2, account_ws.max_row + 1):
            if str(account_ws.cell(row_number, 1).value or "").upper() == member_id.upper():
                account_ws.cell(row_number, 3).value = generate_password_hash(temporary_password)
                account_ws.cell(row_number, 6).value = "Yes"
                break
        account_wb.save(ACCOUNT_DB)
        account_wb.close()
        flash(f"Member registered successfully. Login ID: {member_id} | Temporary password: {temporary_password} "
              "(share it with the member; they must change it at first login).", "success")
        return redirect(url_for("members"))

    return render_template("register.html", member_id=next_member_id(),
                           president_assigned=president_is_assigned(),
                           is_super_admin=session.get("access_role") == "Super Admin")


CREATOR_PHOTO_PREFIX = "data:image/jpeg;base64,"
CREATOR_PHOTO_MAX_UPLOAD = 4 * 1024 * 1024
CREATOR_PHOTO_MAX_ENCODED = 128 * 1024


def save_creator_photo(upload):
    """Normalize an admin-uploaded photo for durable storage in PostgreSQL."""
    if not upload or not upload.filename:
        return ""
    try:
        content = upload.stream.read(CREATOR_PHOTO_MAX_UPLOAD + 1)
        if not content or len(content) > CREATOR_PHOTO_MAX_UPLOAD:
            return ""
        with Image.open(io.BytesIO(content)) as source:
            if source.format not in {"JPEG", "PNG", "WEBP"} or source.width * source.height > 16_000_000:
                return ""
            source.verify()
        with Image.open(io.BytesIO(content)) as source:
            image = ImageOps.exif_transpose(source).convert("RGB")
            image.thumbnail((256, 256))
            output = io.BytesIO()
            image.save(output, format="JPEG", quality=80, optimize=True)
        encoded = base64.b64encode(output.getvalue()).decode("ascii")
        return CREATOR_PHOTO_PREFIX + encoded if len(encoded) <= CREATOR_PHOTO_MAX_ENCODED else ""
    except (OSError, ValueError, UnidentifiedImageError, Image.DecompressionBombError):
        return ""


def creator_photo_is_displayable(photo):
    if valid_photo_url(photo):
        return True
    if not isinstance(photo, str) or not photo.startswith(CREATOR_PHOTO_PREFIX):
        return False
    encoded = photo[len(CREATOR_PHOTO_PREFIX):]
    if not encoded or len(encoded) > CREATOR_PHOTO_MAX_ENCODED:
        return False
    try:
        return base64.b64decode(encoded, validate=True).startswith(b"\xff\xd8\xff")
    except (ValueError, TypeError):
        return False


@app.route("/content-creators", methods=["GET", "POST"])
def content_creators():
    is_admin = session.get("access_role") in ("Admin", "Super Admin")
    if request.method == "POST":
        if not is_admin:
            abort(403)
        creator_csrf_check()
        name = request.form.get("name", "").strip()
        platform = request.form.get("platform", "").strip()
        link = validate_creator_url(platform, request.form.get("url", "").strip())
        if not name or len(name) > 100 or not link:
            flash("Enter a name and a valid HTTPS profile link for the selected platform.", "danger")
            return redirect(url_for("content_creators"))

        upload = request.files.get("photo")
        photo = save_creator_photo(upload) if upload and upload.filename else fetch_creator_photo(platform, link)
        if upload and upload.filename and not photo:
            flash("Use a valid JPEG, PNG, or WebP image up to 4 MB and 16 megapixels.", "danger")
            return redirect(url_for("content_creators"))
        wb = load_workbook(CREATOR_DB)
        ws = wb["Content Creators"]
        username = fetch_creator_username(platform, link)
        profile_name = fetch_creator_profile_name(platform, link)
        ws.append([uuid.uuid4().hex, name, platform, link, photo, username, profile_name])
        wb.save(CREATOR_DB)
        wb.close()
        flash("Creator link added." if photo else "Creator link added, but the platform did not provide a photo. You can upload one below.", "success")
        return redirect(url_for("content_creators"))

    if not session.get("creator_csrf_token"):
        session["creator_csrf_token"] = secrets.token_urlsafe(32)
    wb = load_workbook(CREATOR_DB, read_only=True)
    rows = list(wb["Content Creators"].iter_rows(min_row=2, values_only=True))
    wb.close()
    creators = [(row[0], str(row[6] or row[1] or "Member") if len(row) > 6 else str(row[1] or "Member"), row[2], row[3], row[4] if creator_photo_is_displayable(str(row[4] or "")) else "", "", "",
                 str(row[5] or "") if len(row) > 5 and row[5] else username_from_url(str(row[2]), str(row[3])))
                for row in rows if len(row) >= 5 and row[0]
                and validate_creator_url(str(row[2]), str(row[3]))]
    member_creators = []
    for member in read_members():
        if str(member[21] or "").strip().lower() != "yes":
            continue
        for platform, (link_index, photo_index, _) in MEMBER_CREATOR_PLATFORMS.items():
            link = str(member[link_index] or "").strip()
            if validate_creator_url(platform, link):
                photo = str(member[photo_index] or "")
                photo = photo if valid_photo_url(photo) else ""
                username = str(member[photo_index + 3] or "") or username_from_url(platform, link)
                profile_name = str(member[photo_index + 6] or "").strip()
                member_creators.append((str(member[0]), profile_name or str(member[1] or "Member"), platform,
                                        link, photo, "member", str(member[19] or ""),
                                        username))
    # Keep independently added entries intact, but do not display the same link twice.
    member_links = {(row[2], row[3].rstrip("/").casefold()) for row in member_creators}
    creators = [row for row in creators if (row[2], row[3].rstrip("/").casefold()) not in member_links]
    creators.extend(member_creators)
    return render_template("content_creators.html", creators=creators, is_admin=is_admin)


def creator_csrf_check():
    expected = session.get("creator_csrf_token", "")
    supplied = request.form.get("csrf_token", "")
    if not expected or not secrets.compare_digest(expected.encode("utf-8"), supplied.encode("utf-8")):
        abort(400)


@app.route("/content-creators/member/<member_id>/<platform>/refresh", methods=["POST"])
def refresh_member_creator_photo(member_id, platform):
    role = session.get("access_role")
    if role not in ("Admin", "Super Admin") and not (role == "Member" and session.get("member_id") == member_id):
        abort(403)
    creator_csrf_check()
    if platform not in MEMBER_CREATOR_PLATFORMS:
        abort(404)
    link_index, photo_index, _ = MEMBER_CREATOR_PLATFORMS[platform]
    member = next((row for row in read_members() if str(row[0] or "") == member_id), None)
    if not member or str(member[21] or "").lower() != "yes":
        abort(404)
    link = str(member[link_index] or "").strip()
    if not validate_creator_url(platform, link):
        abort(404)
    photo = fetch_creator_photo(platform, link)
    username = fetch_creator_username(platform, link)
    profile_name = fetch_creator_profile_name(platform, link)
    wb = load_workbook(MEMBER_DB)
    ws = wb["Members"]
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            if str(ws.cell(row_number, 22).value or "").strip().lower() != "yes" or str(ws.cell(row_number, link_index + 1).value or "").strip() != link:
                wb.close()
                flash("The creator link changed. Please refresh the photo again.", "danger")
                return redirect(url_for("content_creators"))
            if valid_photo_url(photo):
                ws.cell(row_number, photo_index + 1).value = photo
            if username:
                ws.cell(row_number, photo_index + 4).value = username
            if profile_name:
                ws.cell(row_number, photo_index + 7).value = profile_name
            wb.save(MEMBER_DB)
            wb.close()
            if photo or username or profile_name:
                message = f"{platform} account details refreshed."
                if not profile_name:
                    message += " The platform did not provide a profile name; the existing name or portal name is used."
                flash(message, "success" if profile_name else "warning")
            else:
                flash(f"{platform} did not provide account details. Existing details were kept.", "danger")
            return redirect(url_for("content_creators"))
    wb.close()
    abort(404)


@app.route("/content-creators/<creator_id>/<action>", methods=["POST"])
def manage_content_creator(creator_id, action):
    if session.get("access_role") not in ("Admin", "Super Admin"):
        abort(403)
    creator_csrf_check()
    if action not in ("delete", "refresh", "upload-photo"):
        abort(404)
    wb = load_workbook(CREATOR_DB)
    ws = wb["Content Creators"]
    for row_number, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if str(row[0] or "") != creator_id:
            continue
        if action == "delete":
            ws.delete_rows(row_number)
            message = "Creator link removed."
        elif action == "upload-photo":
            photo = save_creator_photo(request.files.get("photo"))
            if not photo:
                wb.close()
                flash("Choose a valid JPEG, PNG, or WebP image up to 4 MB and 16 megapixels.", "danger")
                return redirect(url_for("content_creators"))
            ws.cell(row_number, 5).value = photo
            message = "Creator photo uploaded."
        else:
            platform, link = str(row[2] or ""), str(row[3] or "")
            photo = fetch_creator_photo(platform, link) if validate_creator_url(platform, link) else ""
            username = fetch_creator_username(platform, link)
            profile_name = fetch_creator_profile_name(platform, link)
            if not photo and not username and not profile_name:
                wb.close()
                flash("The platform did not provide account details. Existing details were kept.", "danger")
                return redirect(url_for("content_creators"))
            if photo:
                ws.cell(row_number, 5).value = photo
            if username:
                ws.cell(row_number, 6).value = username
            if profile_name:
                ws.cell(row_number, 7).value = profile_name
            message = "Creator account details refreshed."
            if not profile_name:
                message += " The platform did not provide a profile name; the existing or entered name is used."
        wb.save(CREATOR_DB)
        wb.close()
        flash(message, "success")
        return redirect(url_for("content_creators"))
    wb.close()
    abort(404)


@app.route("/events")
def events():
    tab = request.args.get("tab", "events")
    if tab not in ("events", "history", "create"):
        tab = "events"

    history = []
    for event in read_events():
        row = list(event)
        if len(row) < 14:
            row.extend([""] * (14 - len(row)))
        row.append(count_event_attendees(str(row[0] or "")))
        history.append(tuple(row))

    return render_template("events.html", events=read_events(), history=history,
                           event_id=next_event_id(), active_tab=tab)


@app.route("/schedule")
@app.route("/events-history")
def schedule():
    return redirect(url_for("events", tab="history"))


@app.route("/events/create", methods=["GET", "POST"])
def create_event():
    if session.get("access_role") not in ("Admin", "Super Admin"):
        flash("Only Admin or Super Admin can create events.", "danger")
        return redirect(url_for("events"))

    if request.method == "POST":
        event_name = request.form.get("event_name", "").strip()
        event_date = request.form.get("event_date", "").strip()

        if not event_name or not event_date:
            flash("Event name and event date are required.", "danger")
            return redirect(url_for("events", tab="create"))

        wb = load_workbook(EVENT_DB)
        ws = wb["Events"]
        ws.append([
            next_event_id(), event_name, event_date,
            request.form.get("start_time", ""),
            request.form.get("meeting_point", "").strip(),
            request.form.get("destination", "").strip(),
            request.form.get("route", "").strip(),
            request.form.get("marshal", "").strip(),
            request.form.get("capacity", "").strip(),
            request.form.get("weather", "").strip(),
            request.form.get("description", "").strip(),
            request.form.get("status", "Open"),
            request.form.get("event_type", "Club Meeting"),
            0
        ])
        wb.save(EVENT_DB)
        wb.close()
        flash("Event created successfully.", "success")
        return redirect(url_for("events", tab="events"))

    return redirect(url_for("events", tab="create"))


@app.route("/events/<event_id>/attendance", methods=["GET", "POST"])
def event_attendance(event_id):
    event = get_event(event_id)
    if event is None:
        flash("Event not found.", "danger")
        return redirect(url_for("events"))

    access_role = session.get("access_role")
    is_admin = access_role in ("Admin", "Super Admin")
    event_status = str(event[11] or "Open").strip().casefold()
    if access_role == "Member" and event_status == "cancelled":
        flash("Event details are unavailable because this event was cancelled.", "warning")
        return redirect(url_for("events"))

    if request.method == "POST":
        submitted_event_status = request.form.get("event_status", "").strip()
        if is_admin and submitted_event_status:
            if set_event_status(event_id, submitted_event_status):
                flash("Event status updated successfully.", "success")
            else:
                flash("Unable to update event status.", "danger")
            return redirect(url_for("event_attendance", event_id=event_id))

        if not is_admin:
            flash("Use the Attendance Scanner to register your attendance.", "warning")
            return redirect(url_for("attendance_scanner"))

        member_id = request.form.get("member_id", "").strip()
        member_name = request.form.get("member_name", "").strip()
        attendance = request.form.get("attendance", "Pending")
        remarks = request.form.get("remarks", "").strip()
        if not member_id:
            flash("Member ID is required.", "danger")
            return redirect(url_for("event_attendance", event_id=event_id))

        matched_member = next((row for row in read_members() if str(row[0] or "") == member_id), None)
        if matched_member:
            expired_messages = []
            or_expiration_date = parse_expiration(matched_member[14])
            if or_expiration_date and or_expiration_date < date.today():
                expired_messages.append("OR Expiration expired on " + or_expiration_date.isoformat())

            license_expiration_date = parse_expiration(matched_member[17])
            if license_expiration_date and license_expiration_date < date.today():
                expired_messages.append("License Expiration expired on " + license_expiration_date.isoformat())

            if expired_messages:
                flash("Attendance blocked: " + "; ".join(expired_messages) + ". Please renew before registering.", "danger")
                return redirect(url_for("event_attendance", event_id=event_id))

        wb = load_workbook(ATTENDANCE_DB)
        ws = wb["Attendance"]

        found_row = None
        for row_number in range(2, ws.max_row + 1):
            if str(ws.cell(row_number, 1).value or "") == event_id and str(ws.cell(row_number, 3).value or "") == member_id:
                found_row = row_number
                break

        arrival_time = datetime.now().strftime("%Y-%m-%d %I:%M %p")
        values = [event_id, event[1], member_id, member_name, attendance, arrival_time, remarks]

        if found_row:
            for column, value in enumerate(values, start=1):
                ws.cell(found_row, column).value = value
        else:
            ws.append(values)

        wb.save(ATTENDANCE_DB)
        wb.close()
        flash("Attendance saved successfully.", "success")
        return redirect(url_for("event_attendance", event_id=event_id))

    members = read_members()
    records = read_attendance(event_id)
    recorded_ids = {str(row[2] or "") for row in records}
    return render_template("attendance.html", event=event, members=members,
                           records=records, recorded_ids=recorded_ids,
                           is_admin=is_admin)


@app.route("/events/<event_id>/attendance-qr")
def event_attendance_qr(event_id):
    if session.get("access_role") not in ("Admin", "Super Admin"):
        abort(403)
    if get_event(event_id) is None:
        abort(404)

    token = URLSafeSerializer(app.secret_key, salt="event-attendance-qr").dumps(event_id)
    response = send_file(make_qr_image("bigbike-attendance:" + token), mimetype="image/png")
    response.headers["Cache-Control"] = "no-store"
    return response


@app.route("/attendance-scanner", methods=["GET", "POST"])
def attendance_scanner():
    if session.get("access_role") != "Member" or not session.get("member_id"):
        if request.method == "POST":
            return jsonify(error="Attendance scanning is available to signed-in members only."), 403
        abort(403)
    if request.method == "GET":
        return render_template("attendance_scanner.html")

    data = request.get_json(silent=True)
    code = data.get("code") if isinstance(data, dict) else None
    prefix = "bigbike-attendance:"
    if not isinstance(code, str) or not code.startswith(prefix) or len(code) > 1024:
        return jsonify(error="Invalid QR code. Scan an event attendance QR code."), 400
    try:
        event_id = URLSafeSerializer(app.secret_key, salt="event-attendance-qr").loads(code[len(prefix):])
    except BadSignature:
        return jsonify(error="Invalid QR code. Scan an event attendance QR code."), 400
    if not isinstance(event_id, str):
        return jsonify(error="Invalid event QR code."), 400
    event = get_event(event_id)
    if event is None:
        return jsonify(error="This event no longer exists."), 404
    if str(event[11] or "Open").strip().casefold() not in ("open", "scheduled", "ongoing"):
        return jsonify(error="Attendance is closed for this event."), 400

    member_id = str(session["member_id"])
    matched_member = next((row for row in read_members() if str(row[0] or "") == member_id), None)
    if matched_member is None:
        return jsonify(error="Your member profile could not be found."), 404

    expired_messages = []
    or_expiration = parse_expiration(matched_member[14])
    license_expiration = parse_expiration(matched_member[17])
    if or_expiration and or_expiration < date.today():
        expired_messages.append("OR Expiration expired on " + or_expiration.isoformat())
    if license_expiration and license_expiration < date.today():
        expired_messages.append("License Expiration expired on " + license_expiration.isoformat())
    if expired_messages:
        return jsonify(error="Attendance blocked: " + "; ".join(expired_messages) + ". Please renew before registering."), 400

    wb = load_workbook(ATTENDANCE_DB)
    ws = wb["Attendance"]
    found_row = None
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == event_id and str(ws.cell(row_number, 3).value or "") == member_id:
            found_row = row_number
            break

    if found_row and str(ws.cell(found_row, 5).value or "").strip().casefold() == "present":
        wb.close()
        return jsonify(message="Your attendance was already recorded for " + str(event[1]) + ".")

    values = [event_id, event[1], member_id, str(matched_member[1] or ""), "Present",
              datetime.now().strftime("%Y-%m-%d %I:%M %p"), "Event QR scan"]
    if found_row:
        for column, value in enumerate(values, start=1):
            ws.cell(found_row, column).value = value
    else:
        ws.append(values)
    wb.save(ATTENDANCE_DB)
    wb.close()
    return jsonify(message="Attendance recorded for " + str(event[1]) + ".")


@app.route("/members/<member_id>/edit", methods=["POST"])
def edit_member(member_id):
    access_role = session.get("access_role")
    if access_role not in ("Admin", "Super Admin") and not (
        access_role == "Member" and member_id == session.get("member_id")
    ):
        flash("You can only edit your own profile.", "danger")
        return redirect(url_for("dashboard") if access_role else url_for("login"))

    wb = load_workbook(MEMBER_DB)
    ws = wb["Members"]

    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            creator_updates = None
            if "content_creator" in request.form:
                creator_csrf_check()
                creator_status = request.form.get("content_creator", "")
                if creator_status not in ("Yes", "No"):
                    wb.close()
                    flash("Select Yes or No for Content Creator.", "danger")
                    return redirect(url_for("member_detail", member_id=member_id))
                creator_updates = [creator_status]
                if creator_status == "Yes":
                    for platform, field in (("Facebook", "facebook_url"), ("Instagram", "instagram_url"), ("TikTok", "tiktok_url")):
                        link = request.form.get(field, "").strip()
                        if link and not validate_creator_url(platform, link):
                            wb.close()
                            flash(f"Enter a valid HTTPS {platform} profile link.", "danger")
                            return redirect(url_for("member_detail", member_id=member_id))
                        creator_updates.append(link)
            photo_path = str(ws.cell(row_number, 20).value or "")
            if access_role in ("Admin", "Super Admin"):
                updated_photo = save_cropped_photo(member_id, request.form.get("cropped_photo", ""))
                if not updated_photo:
                    updated_photo = save_member_photo(member_id, request.files.get("photo"))
                if updated_photo:
                    photo_path = updated_photo
            if session.get("access_role") == "Member":
                status_value = ws.cell(row_number, 10).value
                or_expiration_value = ws.cell(row_number, 15).value
                license_expiration_value = ws.cell(row_number, 18).value
                role_value = ws.cell(row_number, 21).value or "Member"
                join_date_value = ws.cell(row_number, 13).value
            else:
                status_value = request.form.get("status", "Active")
                or_expiration_value = request.form.get("or_expiration", "").strip()
                license_expiration_value = request.form.get("license_expiration", "").strip()
                role_value = request.form.get("role", ws.cell(row_number, 21).value or "Member").strip()
                join_date_value = ws.cell(row_number, 13).value

                allowed_roles = {"Member", "Admin", "President", "Founder"}
                if session.get("access_role") == "Super Admin":
                    allowed_roles.add("Super Admin")

                current_member_role = str(ws.cell(row_number, 21).value or "Member")
                account = get_account(member_id)
                current_access_role = str(account[3] or "") if account else ""

                if role_value not in allowed_roles:
                    wb.close()
                    flash("Only Super Admin can assign or remove the Super Admin role.", "danger")
                    return redirect(url_for("member_detail", member_id=member_id))
                if current_member_role == "Super Admin" or current_access_role == "Super Admin":
                    if session.get("access_role") != "Super Admin":
                        wb.close()
                        flash("Only Super Admin can change a Super Admin account.", "danger")
                        return redirect(url_for("member_detail", member_id=member_id))
                if role_value == "President" and current_member_role != "President" and president_is_assigned():
                    wb.close()
                    flash("A President is already configured. Select another role.", "danger")
                    return redirect(url_for("member_detail", member_id=member_id))

            values = [
                member_id,
                request.form.get("full_name", "").strip(),
                request.form.get("nickname", "").strip(),
                request.form.get("gender", ""),
                request.form.get("birth_date", ""),
                request.form.get("address", "").strip(),
                request.form.get("phone", "").strip(),
                request.form.get("email", "").strip(),
                request.form.get("emergency_contact", "").strip(),
                status_value,
                request.form.get("bike_model", "").strip(),
                request.form.get("plate_number", "").strip(),
                join_date_value,
                request.form.get("notes", "").strip(),
                or_expiration_value,
                ws.cell(row_number, 16).value,
                ws.cell(row_number, 17).value,
                license_expiration_value,
                ws.cell(row_number, 19).value,
                photo_path,
                role_value
            ]
            for column, value in enumerate(values, start=1):
                ws.cell(row_number, column).value = value
            if creator_updates:
                if creator_updates[0] == "Yes":
                    unavailable = []
                    for platform, (link_index, photo_index, _) in MEMBER_CREATOR_PLATFORMS.items():
                        new_link = creator_updates[link_index - 21]
                        old_link = str(ws.cell(row_number, link_index + 1).value or "").strip()
                        old_photo = str(ws.cell(row_number, photo_index + 1).value or "")
                        old_username = str(ws.cell(row_number, photo_index + 4).value or "")
                        old_profile_name = str(ws.cell(row_number, photo_index + 7).value or "")
                        if new_link != old_link or (new_link and not old_profile_name):
                            profile_name = fetch_creator_profile_name(platform, new_link) if new_link else ""
                            if profile_name or new_link != old_link:
                                ws.cell(row_number, photo_index + 7).value = profile_name
                        if new_link != old_link or (new_link and not old_username):
                            username = fetch_creator_username(platform, new_link) if new_link else ""
                            if username or new_link != old_link:
                                ws.cell(row_number, photo_index + 4).value = username
                        if new_link != old_link or (new_link and not valid_photo_url(old_photo)):
                            photo = fetch_creator_photo(platform, new_link) if new_link else ""
                            if valid_photo_url(photo):
                                ws.cell(row_number, photo_index + 1).value = photo
                            elif new_link != old_link:
                                ws.cell(row_number, photo_index + 1).value = ""
                            if new_link and not valid_photo_url(photo):
                                unavailable.append(platform)
                    if unavailable:
                        flash("Profile photos unavailable from " + ", ".join(unavailable) + "; the member photo will be used instead.", "warning")
                for column, value in enumerate(creator_updates, start=22):
                    ws.cell(row_number, column).value = value
            wb.save(MEMBER_DB)
            wb.close()
            sync_account_access_role(member_id, role_value)
            flash("Member details updated successfully.", "success")
            return redirect(url_for("member_detail", member_id=member_id))

    wb.close()
    flash("Member not found.", "danger")
    return redirect(url_for("members"))


@app.route("/members/<member_id>/renew", methods=["POST"])
def renew_member(member_id):
    or_number = request.form.get("or_number", "").strip()
    or_expiration = request.form.get("or_expiration", "").strip()

    if not or_number:
        flash("OR number from receipt is required.", "danger")
        return redirect(url_for("members"))

    if not or_expiration:
        flash("New OR expiration date is required.", "danger")
        return redirect(url_for("members"))

    wb = load_workbook(MEMBER_DB)
    ws = wb["Members"]

    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            ws.cell(row_number, 15).value = or_expiration
            ws.cell(row_number, 16).value = or_number
            ws.cell(row_number, 17).value = date.today().isoformat()
            wb.save(MEMBER_DB)
            flash("OR renewal saved successfully.", "success")
            return redirect(url_for("members"))

    wb.close()
    flash("Member not found.", "danger")
    return redirect(url_for("members"))


@app.route("/members/<member_id>/renew-license", methods=["POST"])
def renew_license(member_id):
    license_expiration = request.form.get("license_expiration", "").strip()

    if not license_expiration:
        flash("New license expiration date is required.", "danger")
        return redirect(url_for("members"))

    wb = load_workbook(MEMBER_DB)
    ws = wb["Members"]

    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            ws.cell(row_number, 18).value = license_expiration
            ws.cell(row_number, 19).value = date.today().isoformat()
            ws.cell(row_number, 20).value = ws.cell(row_number, 20).value
            wb.save(MEMBER_DB)
            flash("License renewal saved successfully.", "success")
            return redirect(url_for("members"))

    wb.close()
    flash("Member not found.", "danger")
    return redirect(url_for("members"))


@app.route("/members/<member_id>")
def member_detail(member_id):
    access_role = session.get("access_role")
    if not access_role:
        return redirect(url_for("login"))
    if access_role == "Member" and member_id != session.get("member_id"):
        flash("You can only view your own profile.", "danger")
        return redirect(url_for("own_profile"))

    for row in read_members():
        if str(row[0] or "") == member_id:
            member = {
                "id": row[0], "name": row[1], "nickname": row[2],
                "gender": row[3], "birth_date": row[4], "address": row[5],
                "phone": row[6], "email": row[7], "emergency_contact": row[8],
                "status": row[9], "bike": row[10], "plate": row[11],
                "join_date": row[12], "notes": row[13],
                "or_expiration": str(row[14] or ""),
                "or_number": str(row[15] or "") if len(row) > 15 else "",
                "renewal_date": str(row[16] or "") if len(row) > 16 else "",
                "license_expiration": str(row[17] or "") if len(row) > 17 else "",
                "license_renewal_date": str(row[18] or "") if len(row) > 18 else "",
                "photo": str(row[19] or "") if len(row) > 19 else "",
                "role": str(row[20] or "Member") if len(row) > 20 else "Member",
                "content_creator": str(row[21] or "No"),
                "facebook_url": str(row[22] or ""),
                "instagram_url": str(row[23] or ""),
                "tiktok_url": str(row[24] or "")
            }
            can_edit = access_role in ("Admin", "Super Admin") or (access_role == "Member" and member_id == session.get("member_id"))
            attendance_history = read_member_attendance(member_id)
            if can_edit and not session.get("creator_csrf_token"):
                session["creator_csrf_token"] = secrets.token_urlsafe(32)
            return render_template("member_detail.html", member=member,
                                   attendance_history=attendance_history,
                                   can_edit=can_edit,
                                   is_admin=access_role in ("Admin", "Super Admin"),
                                   is_super_admin=access_role == "Super Admin")

    flash("Member not found.", "danger")
    return redirect(url_for("members"))


def read_member_attendance(member_id):
    wb = load_workbook(ATTENDANCE_DB, read_only=True)
    ws = wb["Attendance"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[2] or "") == member_id:
            rows.append(row)
    wb.close()
    return rows


def account_session_setting_key(member_id):
    normalized_id = str(member_id or "").strip().casefold()
    digest = hashlib.sha256(normalized_id.encode("utf-8")).hexdigest()
    return "active_login_session_" + digest


def issue_account_session(member_id):
    token = secrets.token_urlsafe(32)
    set_setting(account_session_setting_key(member_id), token)
    session["login_session_token"] = token


def revoke_account_session(member_id, token=None):
    if not member_id:
        return
    setting_key = account_session_setting_key(member_id)
    active_token = get_setting(setting_key)
    if token is None or (active_token and secrets.compare_digest(str(active_token), str(token))):
        set_setting(setting_key, "")


@app.before_request
def restrict_access():
    if request.endpoint in ("login", "logout", "forgot_password", "static", "serve_uploaded_media") or (request.endpoint or "").startswith("api."):
        return None

    if not session.get("access_role"):
        return redirect(url_for("login"))

    role = session.get("access_role")
    endpoint = request.endpoint or ""
    member_id = str(session.get("member_id") or "")
    presented_token = str(session.get("login_session_token") or "")
    active_token = get_setting(account_session_setting_key(member_id)) if member_id else None
    if (not presented_token or not active_token
            or not secrets.compare_digest(presented_token, str(active_token))):
        session.clear()
        if request.is_json or request.path.startswith("/chat/"):
            return jsonify({"error": "Your session ended because this account signed in on another device."}), 401
        flash("You were signed out because this account signed in on another device.", "warning")
        return redirect(url_for("login"))

    if session.get("must_change_password"):
        allowed_for_password_change = {"member_detail", "own_profile", "change_profile_password", "logout", "static", "serve_uploaded_media", "login", "chat_unread", "merch_unread"}
        if endpoint not in allowed_for_password_change:
            return redirect(url_for("member_detail", member_id=session.get("member_id")))

    if role == "Member":
        allowed = {"dashboard", "save_dashboard_layout", "schedule", "events", "event_attendance", "attendance_scanner", "member_detail", "own_profile", "edit_member", "change_profile_password", "logout", "merch", "purchase_merch", "merch_payment_history", "member_qr", "chat_room", "chat_messages", "chat_unread", "chat_online", "merch_unread", "content_creators", "manage_content_creator", "refresh_member_creator_photo"}
        if endpoint not in allowed:
            return redirect(url_for("own_profile"))
    return None


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("access_role"):
        if session.get("access_role") == "Member":
            return redirect(url_for("member_detail", member_id=session.get("member_id")))
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        member_id = request.form.get("member_id", "").strip()
        password = request.form.get("password", "")
        account = get_account(member_id)

        if account and str(account[4] or "Yes") == "Yes" and check_password_hash(str(account[2] or ""), password):
            session.clear()
            session["member_id"] = str(account[0] or "")
            session["username"] = str(account[1] or "")
            session["access_role"] = str(account[3] or "Member")
            issue_account_session(session["member_id"])

            session["must_change_password"] = str(account[5] or "No") == "Yes"

            if session["must_change_password"]:
                flash("Please change your initial password before continuing.", "warning")
                return redirect(url_for("member_detail", member_id=session["member_id"]))

            if session["access_role"] == "Member":
                if session["must_change_password"]:
                    return redirect(url_for("member_detail", member_id=session["member_id"]))
                return redirect(url_for("dashboard"))
            return redirect(url_for("dashboard"))

        flash("Invalid Member ID or password.", "danger")

    return render_template("login.html")


@app.route("/forgot-password", methods=["GET", "POST"])
def forgot_password():
    if session.get("access_role"):
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        member_id = request.form.get("member_id", "").strip()
        email_address = request.form.get("email", "").strip()
        generic_message = "If the member ID and registered email match, a temporary password will be sent."

        member = next(
            (row for row in read_members()
             if str(row[0] or "").strip().casefold() == member_id.casefold()),
            None,
        )
        stored_email = str(member[7] or "").strip() if member and len(member) > 7 else ""
        if not member or not stored_email or stored_email.casefold() != email_address.casefold():
            flash(generic_message, "success")
            return redirect(url_for("login"))

        smtp_host = os.environ.get("BIGBIKE_SMTP_HOST", "").strip()
        try:
            smtp_port = int(os.environ.get("BIGBIKE_SMTP_PORT", "587"))
        except ValueError:
            app.logger.error("Invalid BIGBIKE_SMTP_PORT value.")
            flash("Password reset email is currently unavailable. Please contact an administrator.", "danger")
            return redirect(url_for("login"))
        smtp_username = os.environ.get("BIGBIKE_SMTP_USERNAME", "").strip()
        smtp_password = os.environ.get("BIGBIKE_SMTP_PASSWORD", "")
        sender = os.environ.get("BIGBIKE_SMTP_FROM", smtp_username).strip()
        if not smtp_host or not sender:
            app.logger.error("Password reset email is not configured (BIGBIKE_SMTP_HOST/BIGBIKE_SMTP_FROM).")
            flash("Password reset email is currently unavailable. Please contact an administrator.", "danger")
            return redirect(url_for("login"))

        temporary_password = secrets.token_urlsafe(12)
        member_name = str(member[1] or "Member").strip()
        message = EmailMessage()
        message["Subject"] = "Vroombado Members Portal Password Reset"
        message["From"] = sender
        message["To"] = stored_email
        message.set_content(
            f"Hi {member_id} - {member_name},\n\n"
            "Your password reset request has been received.\n"
            "Please use the temporary password below to log in to your account:\n\n"
            f"Temporary Password: {temporary_password}\n\n"
            "Please don't share this password with anyone. For security reasons.\n\n"
            "Ride safe and enjoy your ride!\n\n"
            "Best regards,\n"
            "Vroombado Members Portal Admin"
        )

        wb = load_workbook(ACCOUNT_DB)
        ws = wb["Accounts"]
        account_row = next(
            (row_number for row_number in range(2, ws.max_row + 1)
             if str(ws.cell(row_number, 1).value or "").strip().casefold() == member_id.casefold()),
            None,
        )
        if account_row is None:
            wb.close()
            flash(generic_message, "success")
            return redirect(url_for("login"))

        original_hash = ws.cell(account_row, 3).value
        original_must_change = ws.cell(account_row, 6).value
        ws.cell(account_row, 3).value = generate_password_hash(temporary_password)
        ws.cell(account_row, 6).value = "Yes"
        wb.save(ACCOUNT_DB)
        wb.close()

        try:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=20) as smtp:
                smtp.starttls()
                if smtp_username:
                    smtp.login(smtp_username, smtp_password)
                smtp.send_message(message)
        except (OSError, smtplib.SMTPException) as error:
            app.logger.exception("Failed to send password reset email for %s", member_id)
            wb = load_workbook(ACCOUNT_DB)
            ws = wb["Accounts"]
            for row_number in range(2, ws.max_row + 1):
                if str(ws.cell(row_number, 1).value or "").strip().casefold() == member_id.casefold():
                    ws.cell(row_number, 3).value = original_hash
                    ws.cell(row_number, 6).value = original_must_change
                    break
            wb.save(ACCOUNT_DB)
            wb.close()
            flash("Unable to send the reset email. Please try again later or contact an administrator.", "danger")
            return redirect(url_for("login"))

        revoke_account_session(member_id)
        flash(generic_message, "success")
        return redirect(url_for("login"))

    return render_template("forgot_password.html")


@app.route("/logout")
def logout():
    revoke_account_session(session.get("member_id"), session.get("login_session_token"))
    session.clear()
    return redirect(url_for("login"))


def role_required(role):
    def wrapper(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            access_role = session.get("access_role")
            if role == "Admin" and access_role not in ("Admin", "Super Admin"):
                flash("Access denied.", "danger")
                return redirect(url_for("dashboard"))
            return f(*args, **kwargs)
        return decorated_function
    return wrapper



@app.route("/admin/members")
@role_required("Admin")
def admin_members():
    query = request.args.get("q", "").strip().lower()
    rows = read_members()
    rows = [row for row in rows if str(row[20] or "Member") != "Super Admin" and str(row[0] or "") != "VMC-2026-0000"]
    if query:
        rows = [row for row in rows if query in " ".join(str(value or "") for value in row).lower()]

    member_rows = []
    today = date.today()
    for row in rows:
        or_expiration = str(row[14] or "")
        or_expiration_date = parse_expiration(row[14])
        or_expiration = or_expiration_date.isoformat() if or_expiration_date else ""
        progress = 0
        days_left = None
        expiration_state = "No Date"

        if or_expiration_date:
            days_left = (or_expiration_date - today).days
            if days_left < 0:
                progress = 0
                expiration_state = "Expired"
            else:
                progress = max(0, min(100, round((days_left / 365) * 100)))
                expiration_state = "Expiring Soon" if days_left <= 30 else "Valid"

        license_expiration = str(row[17] or "")
        license_expiration_date = parse_expiration(row[17])
        license_expiration = license_expiration_date.isoformat() if license_expiration_date else ""
        license_progress = 0
        license_days_left = None
        license_state = "No Date"

        if license_expiration_date:
            license_days_left = (license_expiration_date - today).days
            if license_days_left < 0:
                license_progress = 0
                license_state = "Expired"
            else:
                license_progress = max(0, min(100, round((license_days_left / 365) * 100)))
                license_state = "Expiring Soon" if license_days_left <= 30 else "Valid"

        member_rows.append({
            "id": row[0], "name": row[1], "nickname": row[2],
            "gender": row[3], "birth_date": row[4], "address": row[5],
            "phone": row[6], "email": row[7], "emergency_contact": row[8],
            "bike": row[10], "plate": row[11], "status": row[9],
            "join_date": row[12], "notes": row[13],
            "or_expiration": or_expiration,
            "or_number": str(row[15] or "") if len(row) > 15 else "",
            "renewal_date": str(row[16] or "") if len(row) > 16 else "",
            "license_expiration": license_expiration,
            "license_renewal_date": str(row[18] or "") if len(row) > 18 else "",
            "photo": str(row[19] or "") if len(row) > 19 else "",
            "role": str(row[20] or "Member") if len(row) > 20 else "Member",
            "license_progress": license_progress,
            "license_days_left": license_days_left,
            "license_state": license_state,
            "progress": progress,
            "days_left": days_left,
            "expiration_state": expiration_state
        })

    return render_template("admin_members.html", members=member_rows, query=query)


@app.route("/admin/members/<member_id>/edit", methods=["POST"])
@role_required("Admin")
def admin_edit_member(member_id):
    wb = load_workbook(MEMBER_DB)
    ws = wb["Members"]

    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            photo_path = str(ws.cell(row_number, 20).value or "")
            updated_photo = save_cropped_photo(member_id, request.form.get("cropped_photo", ""))
            if not updated_photo:
                updated_photo = save_member_photo(member_id, request.files.get("photo"))
            if updated_photo:
                photo_path = updated_photo

            role_value = request.form.get("role", ws.cell(row_number, 21).value or "Member").strip()
            allowed_roles = {"Member", "Admin", "President", "Founder"}
            if session.get("access_role") == "Super Admin":
                allowed_roles.add("Super Admin")

            current_member_role = str(ws.cell(row_number, 21).value or "Member")
            account = get_account(member_id)
            current_access_role = str(account[3] or "") if account else ""

            if role_value not in allowed_roles:
                wb.close()
                flash("Only Super Admin can assign or remove the Super Admin role.", "danger")
                return redirect(url_for("admin_members"))
            if (current_member_role == "Super Admin" or current_access_role == "Super Admin") and session.get("access_role") != "Super Admin":
                wb.close()
                flash("Only Super Admin can change a Super Admin account.", "danger")
                return redirect(url_for("admin_members"))
            if role_value == "President" and current_member_role != "President" and president_is_assigned():
                wb.close()
                flash("A President is already configured. Select another role.", "danger")
                return redirect(url_for("admin_members"))

            values = [
                member_id,
                request.form.get("full_name", "").strip(),
                request.form.get("nickname", "").strip(),
                request.form.get("gender", ""),
                request.form.get("birth_date", ""),
                request.form.get("address", "").strip(),
                request.form.get("phone", "").strip(),
                request.form.get("email", "").strip(),
                request.form.get("emergency_contact", "").strip(),
                request.form.get("status", "Active"),
                request.form.get("bike_model", "").strip(),
                request.form.get("plate_number", "").strip(),
                ws.cell(row_number, 13).value,
                request.form.get("notes", "").strip(),
                request.form.get("or_expiration", "").strip(),
                ws.cell(row_number, 16).value,
                ws.cell(row_number, 17).value,
                request.form.get("license_expiration", "").strip(),
                ws.cell(row_number, 19).value,
                photo_path,
                request.form.get("role", ws.cell(row_number, 21).value or "Member")
            ]
            for column, value in enumerate(values, start=1):
                ws.cell(row_number, column).value = value
            wb.save(MEMBER_DB)
            wb.close()
            flash("Member details updated successfully.", "success")
            return redirect(url_for("admin_members"))

    wb.close()
    flash("Member not found.", "danger")
    return redirect(url_for("admin_members"))


@app.route("/admin/members/<member_id>/delete", methods=["POST"])
@role_required("Admin")
def admin_delete_member(member_id):
    wb = load_workbook(MEMBER_DB)
    ws = wb["Members"]

    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            ws.delete_rows(row_number)
            wb.save(MEMBER_DB)
            flash("Member deleted successfully.", "success")
            return redirect(url_for("admin_members"))

    wb.close()
    flash("Member not found.", "danger")
    return redirect(url_for("admin_members"))


@app.route("/admin/events")
@role_required("Admin")
def admin_events():
    return render_template("admin_events.html", events=read_events())


@app.route("/admin/events/create", methods=["GET", "POST"])
@role_required("Admin")
def admin_create_event():
    if request.method == "POST":
        event_name = request.form.get("event_name", "").strip()
        event_date = request.form.get("event_date", "").strip()

        if not event_name or not event_date:
            flash("Event name and event date are required.", "danger")
            return redirect(url_for("admin_create_event"))

        wb = load_workbook(EVENT_DB)
        ws = wb["Events"]
        ws.append([
            next_event_id(), event_name, event_date,
            request.form.get("start_time", ""),
            request.form.get("meeting_point", "").strip(),
            request.form.get("destination", "").strip(),
            request.form.get("route", "").strip(),
            request.form.get("marshal", "").strip(),
            request.form.get("capacity", "").strip(),
            request.form.get("weather", "").strip(),
            request.form.get("description", "").strip(),
            request.form.get("status", "Scheduled"),
            request.form.get("event_type", "Club Meeting"),
            0
        ])
        wb.save(EVENT_DB)
        flash("Event created successfully.", "success")
        return redirect(url_for("admin_events"))

    return render_template("admin_create_event.html", event_id=next_event_id())


@app.route("/admin/events/<event_id>/edit", methods=["POST"])
@role_required("Admin")
def admin_edit_event(event_id):
    wb = load_workbook(EVENT_DB)
    ws = wb["Events"]

    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == event_id:
            values = [
                event_id,
                request.form.get("event_name", "").strip(),
                request.form.get("event_date", "").strip(),
                request.form.get("start_time", ""),
                request.form.get("meeting_point", "").strip(),
                request.form.get("destination", "").strip(),
                request.form.get("route", "").strip(),
                request.form.get("marshal", "").strip(),
                request.form.get("capacity", "").strip(),
                request.form.get("weather", "").strip(),
                request.form.get("description", "").strip(),
                request.form.get("status", "Scheduled"),
                request.form.get("event_type", "Club Meeting")
            ]
            for column, value in enumerate(values, start=1):
                ws.cell(row_number, column).value = value
            wb.save(EVENT_DB)
            flash("Event details updated successfully.", "success")
            return redirect(url_for("admin_events"))

    wb.close()
    flash("Event not found.", "danger")
    return redirect(url_for("admin_events"))


@app.route("/admin/events/<event_id>/delete", methods=["POST"])
@role_required("Admin")
def admin_delete_event(event_id):
    wb = load_workbook(EVENT_DB)
    ws = wb["Events"]

    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == event_id:
            ws.delete_rows(row_number)
            wb.save(EVENT_DB)
            flash("Event deleted successfully.", "success")
            return redirect(url_for("admin_events"))

    wb.close()
    flash("Event not found.", "danger")
    return redirect(url_for("admin_events"))


@app.route("/admin/attendance")
@role_required("Admin")
def admin_attendance():
    events = read_events()
    return render_template("admin_attendance.html", events=events)


@app.route("/admin/events/<event_id>/attendance", methods=["GET", "POST"])
@role_required("Admin")
def admin_event_attendance(event_id):
    event = get_event(event_id)
    if event is None:
        flash("Event not found.", "danger")
        return redirect(url_for("admin_events"))

    if request.method == "POST":
        member_id = request.form.get("member_id", "").strip()
        member_name = request.form.get("member_name", "").strip()
        attendance = request.form.get("attendance", "Pending")
        remarks = request.form.get("remarks", "").strip()
        event_status = request.form.get("event_status", "").strip()

        if not member_id:
            flash("Member ID is required.", "danger")
            return redirect(url_for("admin_event_attendance", event_id=event_id))

        matched_member = next((row for row in read_members() if str(row[0] or "") == member_id), None)
        if matched_member:
            expired_messages = []
            or_expiration_date = parse_expiration(matched_member[14])
            if or_expiration_date and or_expiration_date < date.today():
                expired_messages.append("OR Expiration expired on " + or_expiration_date.isoformat())

            license_expiration_date = parse_expiration(matched_member[17])
            if license_expiration_date and license_expiration_date < date.today():
                expired_messages.append("License Expiration expired on " + license_expiration_date.isoformat())

            if expired_messages:
                flash("Attendance blocked: " + "; ".join(expired_messages) + ". Please renew before registering.", "danger")
                return redirect(url_for("admin_event_attendance", event_id=event_id))

        wb = load_workbook(ATTENDANCE_DB)
        ws = wb["Attendance"]

        found_row = None
        for row_number in range(2, ws.max_row + 1):
            if str(ws.cell(row_number, 1).value or "") == event_id and str(ws.cell(row_number, 3).value or "") == member_id:
                found_row = row_number
                break

        arrival_time = datetime.now().strftime("%Y-%m-%d %I:%M %p")
        values = [event_id, event[1], member_id, member_name, attendance, arrival_time, remarks]

        if found_row:
            for column, value in enumerate(values, start=1):
                ws.cell(found_row, column).value = value
        else:
            ws.append(values)

        wb.save(ATTENDANCE_DB)
        flash("Attendance saved successfully.", "success")
        return redirect(url_for("admin_event_attendance", event_id=event_id))

    members = read_members()
    records = read_attendance(event_id)
    recorded_ids = {str(row[2] or "") for row in records}
    return render_template("admin_attendance_detail.html", event=event, members=members,
                           records=records, recorded_ids=recorded_ids)


@app.route("/admin/settings/update", methods=["POST"])
@role_required("Admin")
def admin_update_settings():
    branding = read_branding_settings()
    system_name = request.form.get("system_name", "").strip()
    if not system_name or len(system_name) > 80:
        flash("System name is required and must be 80 characters or fewer.", "danger")
        return redirect(url_for("administration"))

    branding["system_name"] = system_name
    for key, field_name, clear_field in (
        ("login_logo", "login_logo", "clear_login_logo"),
        ("sidebar_logo", "sidebar_logo", "clear_sidebar_logo"),
    ):
        if request.form.get(clear_field) == "Yes":
            branding[key] = ""
        upload = request.files.get(field_name)
        if upload and upload.filename:
            logo_path = save_branding_logo(upload)
            if not logo_path:
                flash("Choose a valid PNG, JPEG, or WebP image for each logo.", "danger")
                return redirect(url_for("administration"))
            branding[key] = logo_path

    set_setting("system_branding", branding)
    flash("System branding updated successfully.", "success")
    return redirect(url_for("administration"))


@app.route("/administration")
@role_required("Admin")
def administration():
    if not session.get("theme_csrf_token"):
        session["theme_csrf_token"] = secrets.token_urlsafe(32)
    members_by_id = {
        str(row[0] or "").strip().casefold(): row
        for row in read_members()
        if str(row[0] or "").strip()
    }
    admin_users = []
    listed_member_ids = set()
    for account in read_accounts():
        if len(account) < 5:
            continue
        member_id = str(account[0] or "").strip()
        member = members_by_id.get(member_id.casefold(), ())
        member_role = str(member[20] or "Admin").strip() if len(member) > 20 else "Admin"
        if (str(account[3] or "").strip() != "Admin"
                and member_role_to_access_role(member_role) != "Admin"):
            continue
        admin_users.append({
            "member_id": member_id,
            "name": str(member[1] or "") if len(member) > 1 else "System account",
            "username": str(account[1] or ""),
            "member_role": member_role,
            "status": "Active" if str(account[4] or "Yes").strip().lower() == "yes" else "Disabled",
        })
        if member_id:
            listed_member_ids.add(member_id.casefold())

    for member_id, member in members_by_id.items():
        if member_id in listed_member_ids or len(member) <= 20:
            continue
        member_role = str(member[20] or "").strip()
        if member_role_to_access_role(member_role) != "Admin":
            continue
        admin_users.append({
            "member_id": str(member[0] or "").strip(),
            "name": str(member[1] or ""),
            "username": "",
            "member_role": member_role,
            "status": "No account",
        })

    admin_users.sort(key=lambda user: (user["name"].lower(), user["member_id"].lower()))
    return render_template("administration.html", admin_users=admin_users,
                           branding=read_branding_settings())


@app.route("/admin/theme", methods=["POST"])
@role_required("Admin")
def update_portal_theme():
    expected = session.get("theme_csrf_token", "")
    supplied = request.form.get("csrf_token", "")
    if not expected or not secrets.compare_digest(expected.encode("utf-8"), supplied.encode("utf-8")):
        abort(400)
    if request.form.get("action") == "reset":
        colors = DEFAULT_THEME_COLORS.copy()
    elif request.form.get("action") == "save":
        colors = {key: request.form.get(key, "").strip().lower() for key in DEFAULT_THEME_COLORS}
        if not all(valid_theme_color(value) for value in colors.values()):
            flash("Choose dark colors with sufficient contrast against white text.", "danger")
            return redirect(url_for("administration") + "#theme-settings")
    else:
        abort(400)
    set_setting("portal_theme_colors", colors)
    flash("Portal colors updated for everyone.", "success")
    return redirect(url_for("administration") + "#theme-settings")


def collect_report_sections(event_id=""):
    attendance_wb = load_workbook(ATTENDANCE_DB, read_only=True, data_only=True)
    attendance_ws = attendance_wb["Attendance"]
    attendance_rows = [
        row for row in attendance_ws.iter_rows(min_row=2, values_only=True)
        if any(value not in (None, "") for value in row)
    ]
    attendance_wb.close()
    if event_id:
        attendance_rows = [row for row in attendance_rows if str(row[0] or "") == event_id]

    payment_rows = read_merch_payments()

    purchasers = []
    total_sales = 0.0
    for row in payment_rows:
        quantity = row[5] if len(row) > 5 else ""
        amount = row[6] if len(row) > 6 else ""
        status = str(row[8] or "") if len(row) > 8 else ""
        if status.strip().lower() == "paid":
            try:
                total_sales += float(str(amount or 0).replace(",", ""))
            except (TypeError, ValueError):
                pass
        purchasers.append((
            row[1] if len(row) > 1 else "", row[2] if len(row) > 2 else "",
            row[3] if len(row) > 3 else "", row[4] if len(row) > 4 else "",
            quantity, amount, row[7] if len(row) > 7 else "", status,
            row[11] if len(row) > 11 else "",
        ))

    member_headers = [header for index, header in enumerate(MEMBER_HEADERS) if index != 19]
    member_rows = [tuple(value for index, value in enumerate(row) if index != 19) for row in read_members()]

    report_sections = [
        {"key": "members", "id": "members-report", "title": "Members Report", "headers": member_headers, "rows": member_rows},
        {"key": "events", "id": "events-report", "title": "Events Report", "headers": EVENT_HEADERS, "rows": read_events()},
        {"key": "attendance", "id": "attendance-report", "title": "Attendance Report", "headers": ATTENDANCE_HEADERS, "rows": attendance_rows},
        {"key": "merchandise", "id": "merchandise-report", "title": "Merchandise Report", "headers": MERCH_HEADERS, "rows": read_all_merchandise()},
        {"key": "payments", "id": "payment-report", "title": "Payment Report", "headers": MERCH_PAYMENT_HEADERS, "rows": payment_rows},
        {"key": "merchandise-sales", "id": "merchandise-sales-report", "title": "Merchandise Sales & Purchasers", "headers": ["Member ID", "Member Name", "Merchandise ID", "Merchandise Name", "Quantity", "Amount", "Payment Method", "Payment Status", "Payment Date"], "rows": purchasers, "total_sales": total_sales},
    ]
    for section in report_sections:
        section["count"] = len(section["rows"])
    return report_sections


@app.route("/reports")
@role_required("Admin")
def reports():
    event_id = request.args.get("event_id", "").strip()
    report_sections = collect_report_sections(event_id=event_id)
    events = read_events()
    return render_template(
        "reports.html",
        report_sections=report_sections,
        events=events,
        event_id=event_id,
    )


@app.route("/reports/export/<report_key>")
@role_required("Admin")
def export_report(report_key):
    valid_keys = {"all", "members", "events", "attendance", "merchandise", "payments", "merchandise-sales"}
    if report_key not in valid_keys:
        abort(404)

    report_sections = collect_report_sections(event_id=request.args.get("event_id", "").strip())
    selected_sections = report_sections if report_key == "all" else [
        section for section in report_sections if section["key"] == report_key
    ]
    workbook = ExcelWorkbook()
    workbook.remove(workbook.active)
    for section in selected_sections:
        worksheet = workbook.create_sheet(section["title"][:31])
        worksheet.append(section["headers"])
        for row in section["rows"]:
            safe_row = []
            for value in row:
                if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
                    value = "'" + value
                safe_row.append(value)
            worksheet.append(safe_row)
        data_end_row = worksheet.max_row
        if "total_sales" in section:
            worksheet.append([])
            worksheet.append(["Total Sales (Paid)", round(section["total_sales"], 2)])
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = f"A1:{worksheet.cell(row=1, column=worksheet.max_column).column_letter}{data_end_row}"
        for column_cells in worksheet.columns:
            column_letter = column_cells[0].column_letter
            max_length = min(max((len(str(cell.value or "")) for cell in column_cells), default=0) + 2, 48)
            worksheet.column_dimensions[column_letter].width = max(12, max_length)

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    filename = f"bigbike_{report_key}_report.xlsx"
    return send_file(output, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name=filename)


@app.route("/admin")
@app.route("/super-admin")
@role_required("Admin")
def legacy_admin_page_redirect():
    return redirect(url_for("administration"))


@app.route("/generate_qr_code", methods=["POST"])
def generate_qr_code():
    data = request.form.get("data", "").strip()
    if not data:
        flash("No data provided for barcode generation.", "danger")
        return redirect(request.referrer or url_for("dashboard"))

    try:
        img = qrcode.make(data)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        return send_file(buf, mimetype="image/png", as_attachment=True, download_name="barcode.png")
    except Exception as e:
        flash(f"Error generating barcode: {str(e)}", "danger")
        return redirect(request.referrer or url_for("dashboard"))


@app.route("/barcode/member/<member_id>")
@app.route("/qr/member/<member_id>")
def member_qr(member_id):
    buf = io.BytesIO()
    qrcode.make(member_id).save(buf, format="PNG")
    buf.seek(0)
    return send_file(buf, mimetype="image/png", download_name=member_id + "-barcode.png")


@app.route("/profile")
def own_profile():
    member_id = session.get("member_id")
    if not member_id:
        return redirect(url_for("login"))
    return redirect(url_for("member_detail", member_id=member_id))


def chat_message_number(message_id):
    value = str(message_id or "")
    return int(value[3:]) if value.startswith("MSG") and value[3:].isdigit() else 0


def latest_chat_message_id():
    wb = load_workbook(CHAT_DB, read_only=True)
    ws = wb["Chat Messages"]
    latest = max(
        (str(row[0] or "") for row in ws.iter_rows(min_row=2, values_only=True)),
        key=chat_message_number,
        default="",
    )
    wb.close()
    return latest


def mark_chat_read(member_id):
    latest = latest_chat_message_id()
    wb = load_workbook(CHAT_READ_DB)
    ws = wb["Chat Read Receipts"]
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            ws.cell(row_number, 2).value = latest
            wb.save(CHAT_READ_DB)
            wb.close()
            return
    ws.append([member_id, latest])
    wb.save(CHAT_READ_DB)
    wb.close()


def count_unread_chat_messages(member_id):
    wb = load_workbook(CHAT_READ_DB, read_only=True)
    ws = wb["Chat Read Receipts"]
    last_read_number = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0] or "") == member_id:
            last_read_number = chat_message_number(row[1] if len(row) > 1 else "")
            break
    wb.close()

    wb = load_workbook(CHAT_DB, read_only=True)
    ws = wb["Chat Messages"]
    unread_count = sum(
        1
        for row in ws.iter_rows(min_row=2, values_only=True)
        if str(row[1] or "") != member_id
        and chat_message_number(row[0] if row else "") > last_read_number
    )
    wb.close()
    return unread_count


def presence_setting_key(member_id):
    normalized_id = str(member_id or "").strip().casefold()
    return "online_presence_" + hashlib.sha256(normalized_id.encode("utf-8")).hexdigest()


def mark_member_online(member_id):
    if str(member_id or "").strip():
        set_setting(presence_setting_key(member_id), time.time())


@app.route("/chat/online")
def chat_online():
    now = time.time()
    names = {
        str(row[0] or "").strip().casefold(): str(row[1] or row[0]).strip()
        for row in read_members() if str(row[0] or "").strip()
    }
    online = []
    seen = set()
    for account in read_accounts():
        member_id = str(account[0] or "").strip()
        key = member_id.casefold()
        access_role = str(account[3] or "Member").strip().casefold() if len(account) > 3 else "member"
        if (not key or key in seen
                or access_role == "super admin"
                or str(account[4] or "Yes").strip().casefold() != "yes"):
            continue
        seen.add(key)
        try:
            last_seen = float(get_setting(presence_setting_key(member_id)) or 0)
        except (TypeError, ValueError):
            continue
        if 0 <= now - last_seen <= ONLINE_PRESENCE_SECONDS:
            online.append({"name": names.get(key) or str(account[1] or member_id)})
    online.sort(key=lambda member: member["name"].casefold())
    response = jsonify(online)
    response.headers["Cache-Control"] = "no-store"
    return response


@app.route("/chat", methods=["GET", "POST"])
def chat_room():
    mark_member_online(str(session.get("member_id") or ""))
    if request.method == "POST":
        message = request.form.get("message", "").strip()
        if not message or len(message) > 500:
            return redirect(url_for("chat_room"))
        message = profanity.censor(message, censor_char="*")

        member_id = str(session.get("member_id") or "")
        member_name = member_id
        for row in read_members():
            if str(row[0] or "") == member_id:
                member_name = str(row[1] or member_id)
                break

        wb = load_workbook(CHAT_DB)
        ws = wb["Chat Messages"]
        largest = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            value = str(row[0] or "")
            if value.startswith("MSG") and value[3:].isdigit():
                largest = max(largest, int(value[3:]))
        ws.append([
            f"MSG{largest + 1:04d}", member_id, member_name, message,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ])
        wb.save(CHAT_DB)
        wb.close()
        return redirect(url_for("chat_room"))

    mark_chat_read(str(session.get("member_id") or ""))
    return render_template("chat.html")


@app.route("/chat/messages")
def chat_messages():
    wb = load_workbook(CHAT_DB, read_only=True)
    ws = wb["Chat Messages"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    messages = []
    for row in rows[-200:]:
        if any(row):
            messages.append({
                "id": str(row[0] or ""),
                "member_id": str(row[1] or ""),
                "member_name": str(row[2] or ""),
                "message": str(row[3] or ""),
                "sent_at": str(row[4] or "")
            })
    mark_chat_read(str(session.get("member_id") or ""))
    return jsonify(messages)


@app.route("/chat/unread")
def chat_unread():
    member_id = str(session.get("member_id") or "")
    mark_member_online(member_id)
    return jsonify({"count": count_unread_chat_messages(member_id)})


def read_merchandise_status(item):
    status = str(item[8] or "Available")
    available_date = str(item[9] or "")
    if status not in ("Available", "Coming Soon", "Not Available"):
        status = "Available"
    return status, available_date


@app.route("/members/<member_id>/reset-password", methods=["GET", "POST"])
def reset_member_password(member_id):
    if request.method == "GET":
        if session.get("access_role") in ("Admin", "Super Admin"):
            return redirect(url_for("members"))
        return redirect(url_for("login"))

    if session.get("access_role") not in ("Admin", "Super Admin"):
        flash("Only Admin or Super Admin can reset passwords.", "danger")
        return redirect(url_for("members"))

    alphabet = string.ascii_letters + string.digits
    temporary_password = "".join(secrets.choice(alphabet) for _ in range(10))

    wb = load_workbook(ACCOUNT_DB)
    ws = wb["Accounts"]
    found = False
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == member_id:
            ws.cell(row_number, 3).value = generate_password_hash(temporary_password)
            ws.cell(row_number, 6).value = "Yes"
            found = True
            break

    if not found:
        ensure_member_account(member_id)
        wb = load_workbook(ACCOUNT_DB)
        ws = wb["Accounts"]
        for row_number in range(2, ws.max_row + 1):
            if str(ws.cell(row_number, 1).value or "") == member_id:
                ws.cell(row_number, 3).value = generate_password_hash(temporary_password)
                ws.cell(row_number, 6).value = "Yes"
                break

    wb.save(ACCOUNT_DB)
    wb.close()
    revoke_account_session(member_id)
    flash("Password reset successfully. Temporary password: " + temporary_password, "success")
    return redirect(url_for("members"))


@app.route("/merch", methods=["GET", "POST"])
def merch():
    role = session.get("access_role")
    if request.method == "POST" and role not in ("Admin", "Super Admin"):
        return redirect(url_for("merch"))

    if request.method == "POST":
        action = request.form.get("action", "create")
        wb = load_workbook(MERCH_DB)
        ws = wb["Merchandise"]

        if action == "delete":
            merch_id = request.form.get("merch_id", "")
            for row_number in range(2, ws.max_row + 1):
                if str(ws.cell(row_number, 1).value or "") == merch_id:
                    ws.delete_rows(row_number)
                    wb.save(MERCH_DB)
                    wb.close()
                    flash("Merchandise deleted successfully.", "success")
                    return redirect(url_for("merch"))
            wb.close()
            flash("Merchandise not found.", "danger")
            return redirect(url_for("merch"))

        merch_id = request.form.get("merch_id", "") if action == "edit" else next_merch_id()
        name = request.form.get("name", "").strip()
        price = request.form.get("price", "0").strip()
        if not name:
            wb.close()
            flash("Merchandise name is required.", "danger")
            return redirect(url_for("merch"))

        existing = None
        target_row = None
        if action == "edit":
            for row_number in range(2, ws.max_row + 1):
                if str(ws.cell(row_number, 1).value or "") == merch_id:
                    target_row = row_number
                    existing = [ws.cell(row_number, column).value for column in range(1, 11)]
                    break
            if target_row is None:
                wb.close()
                flash("Merchandise not found.", "danger")
                return redirect(url_for("merch"))
        else:
            target_row = ws.max_row + 1

        photo = ""
        upload_photo = request.files.get("photo")
        if upload_photo:
            photo = save_merch_image(upload_photo, MERCH_QR_DIR)
        elif existing:
            photo = existing[4] or ""

        qr_codes = []
        if not request.form.get("clear_qr_codes"):
            if existing:
                qr_codes = str(existing[5] or "").split("||") if str(existing[5] or "") else []
        for upload in request.files.getlist("qr_codes"):
            qr_path = save_merch_image(upload, MERCH_QR_DIR)
            if qr_path:
                qr_codes.append(qr_path)

        values = [
            merch_id, name, request.form.get("description", "").strip(), price,
            photo, "||".join(qr_codes), request.form.get("available", "Yes"),
            existing[7] if existing and existing[7] else datetime.now().isoformat(timespec="microseconds"),
            request.form.get("status", "Available"),
            request.form.get("available_date", "")
        ]
        for column, value in enumerate(values, start=1):
            ws.cell(target_row, column).value = value
        wb.save(MERCH_DB)
        wb.close()
        flash("Merchandise saved successfully.", "success")
        return redirect(url_for("merch"))

    merchandise = read_all_merchandise() if role in ("Admin", "Super Admin") else read_merchandise()
    query = request.args.get("q", "").strip().lower()
    if query:
        merchandise = [item for item in merchandise
                       if query in " ".join(str(value or "") for value in item).lower()]

    try:
        page = max(1, int(request.args.get("page", "1")))
    except (TypeError, ValueError):
        page = 1
    page_size = 10
    total_items = len(merchandise)
    total_pages = max(1, (total_items + page_size - 1) // page_size)
    page = min(page, total_pages)
    start = (page - 1) * page_size
    merchandise = merchandise[start:start + page_size]
    if role == "Member":
        member_id = session.get("member_id")
        payments = read_merch_payments(member_id) if member_id else []
    else:
        payments = read_merch_payments()
    mark_merchandise_read(str(session.get("member_id") or ""))
    return render_template("merch.html", merchandise=merchandise, payments=payments,
                           query=query, page=page, total_pages=total_pages,
                           total_items=total_items)


@app.route("/merch/unread")
def merch_unread():
    member_id = str(session.get("member_id") or "")
    return jsonify({"count": count_unread_merchandise(member_id)})


@app.route("/merch/<merch_id>/purchase", methods=["POST"])
def purchase_merch(merch_id):
    quantity = int(request.form.get("quantity", "1") or 1)
    if quantity < 1:
        quantity = 1
    method = request.form.get("payment_method", "Cash")
    reference = request.form.get("reference", "").strip()

    wb = load_workbook(MERCH_DB, read_only=True)
    ws = wb["Merchandise"]
    item = next((row for row in ws.iter_rows(min_row=2, values_only=True) if str(row[0] or "") == merch_id), None)
    wb.close()
    if item is None:
        flash("Merchandise not found.", "danger")
        return redirect(url_for("merch"))

    try:
        total = float(str(item[3] or 0).replace(",", "")) * quantity
    except (TypeError, ValueError):
        total = 0

    proof_path = save_merch_image(request.files.get("proof_photo"), MERCH_PROOF_DIR)
    member_id = session.get("member_id") or ""
    member_name = member_id
    for row in read_members():
        if str(row[0] or "") == member_id:
            member_name = str(row[1] or member_id)
            break

    wb = load_workbook(MERCH_PAYMENT_DB)
    ws = wb["Merch Payments"]
    payment_id = next_payment_id()
    status = "For Verification" if method != "Cash" and proof_path else ("Pending" if method == "Cash" else "For Verification")
    ws.append([payment_id, member_id, member_name, merch_id, str(item[1] or ""), quantity,
               f"{total:.2f}", method, status, proof_path, reference,
               datetime.now().strftime("%Y-%m-%d %H:%M:%S"), ""])
    wb.save(MERCH_PAYMENT_DB)
    wb.close()
    flash("Payment submitted successfully.", "success")
    return redirect(url_for("merch_payment_history"))


@app.route("/merch/payments")
def merch_payment_history():
    role = session.get("access_role")
    member_id = session.get("member_id") if role == "Member" else None
    if role == "Member":
        payments = read_merch_payments(member_id) if member_id else []
    else:
        payments = read_merch_payments()
    return render_template("merch_payments.html", payments=payments)


@app.route("/merch/payments/<payment_id>/verify", methods=["POST"])
def verify_merch_payment(payment_id):
    if session.get("access_role") not in ("Admin", "Super Admin"):
        flash("Only Admin or Super Admin can verify payments.", "danger")
        return redirect(url_for("merch_payment_history"))

    new_status = request.form.get("status", "Paid")
    wb = load_workbook(MERCH_PAYMENT_DB)
    ws = wb["Merch Payments"]
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "") == payment_id:
            ws.cell(row_number, 9).value = new_status
            ws.cell(row_number, 13).value = session.get("member_id")
            wb.save(MERCH_PAYMENT_DB)
            wb.close()
            flash("Payment status updated successfully.", "success")
            return redirect(url_for("merch_payment_history"))
    wb.close()
    flash("Payment not found.", "danger")
    return redirect(url_for("merch_payment_history"))


@app.route("/events/<event_id>/status", methods=["POST"])
def event_status(event_id):
    if session.get("access_role") not in ("Admin", "Super Admin"):
        flash("Only Admin or Super Admin can change event status.", "danger")
        return redirect(url_for("events"))

    status = request.form.get("event_status", "Scheduled")
    if set_event_status(event_id, status):
        flash("Event status updated successfully.", "success")
    else:
        flash("Unable to update event status.", "danger")
    return redirect(url_for("events"))


@app.route("/profile/change-password", methods=["POST"])
def change_profile_password():
    member_id = session.get("member_id")
    if not member_id:
        return redirect(url_for("login"))

    current_password = request.form.get("current_password", "")
    new_password = request.form.get("new_password", "")
    confirm_password = request.form.get("confirm_password", "")

    if not new_password or len(new_password) < 6:
        flash("New password must be at least 6 characters.", "danger")
        return redirect(url_for("member_detail", member_id=member_id))
    if new_password != confirm_password:
        flash("New password and confirmation do not match.", "danger")
        return redirect(url_for("member_detail", member_id=member_id))

    wb = load_workbook(ACCOUNT_DB)
    ws = wb["Accounts"]
    for row_number in range(2, ws.max_row + 1):
        if str(ws.cell(row_number, 1).value or "").upper() == member_id.upper():
            stored_hash = str(ws.cell(row_number, 3).value or "")
            if stored_hash and not check_password_hash(stored_hash, current_password):
                wb.close()
                flash("Current password is incorrect.", "danger")
                return redirect(url_for("member_detail", member_id=member_id))
            ws.cell(row_number, 3).value = generate_password_hash(new_password)
            ws.cell(row_number, 6).value = "No"
            session["must_change_password"] = False
            issue_account_session(member_id)
            wb.save(ACCOUNT_DB)
            wb.close()
            flash("Password changed successfully.", "success")
            return redirect(url_for("member_detail", member_id=member_id))

    wb.close()
    flash("Account not found.", "danger")
    return redirect(url_for("member_detail", member_id=member_id))


if __name__ == "__main__":
    host = os.environ.get("BIGBIKE_HOST", "0.0.0.0")
    port = int(os.environ.get("BIGBIKE_PORT", "5000"))
    app.run(host=host, port=port, debug=False, use_reloader=False)
