from flask import jsonify, session
from pathlib import Path
from postgres_xlsx import load_workbook

from . import api

BASE_DIR = Path(__file__).resolve().parent.parent
MEMBER_DB = BASE_DIR / "BigBikeMembers.xlsx"
EVENT_DB = BASE_DIR / "BigBikeEvents.xlsx"
ATTENDANCE_DB = BASE_DIR / "BigBikeAttendance.xlsx"
MERCH_DB = BASE_DIR / "BigBikeMerchandise.xlsx"
MERCH_PAYMENT_DB = BASE_DIR / "BigBikeMerchPayments.xlsx"
ACCOUNT_DB = BASE_DIR / "BigBikeAccounts.xlsx"


def require_session_role(*allowed_roles):
    role = session.get("access_role")
    if role not in allowed_roles:
        return False
    return True


def excel_rows(path, sheet_name):
    workbook = load_workbook(path, read_only=True)
    ws = workbook[sheet_name]
    rows = [list(row) for row in ws.iter_rows(values_only=True)]
    workbook.close()
    return rows


@api.get("/health")
def health():
    return jsonify({"status": "running", "service": "Vroombado Members Portal API", "database": "PostgreSQL"})


@api.get("/members")
def api_members():
    if not session.get("access_role"):
        return jsonify({"error": "Authentication required"}), 401

    rows = excel_rows(MEMBER_DB, "Members")
    headers = rows[0] if rows else []
    data = []
    for row in rows[1:]:
        if any(row):
            item = {headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))}
            data.append(item)
    return jsonify(data)


@api.get("/members/<member_id>")
def api_member(member_id):
    if not session.get("access_role"):
        return jsonify({"error": "Authentication required"}), 401

    role = session.get("access_role")
    if role == "Member" and member_id != session.get("member_id"):
        return jsonify({"error": "You can only access your own profile"}), 403

    rows = excel_rows(MEMBER_DB, "Members")
    headers = rows[0]
    for row in rows[1:]:
        if str(row[0] or "") == member_id:
            return jsonify({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
    return jsonify({"error": "Member not found"}), 404


@api.get("/events")
def api_events():
    if not session.get("access_role"):
        return jsonify({"error": "Authentication required"}), 401

    rows = excel_rows(EVENT_DB, "Events")
    headers = rows[0] if rows else []
    data = []
    for row in rows[1:]:
        if any(row):
            data.append({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
    return jsonify(data)


@api.get("/events/<event_id>/attendance")
def api_event_attendance(event_id):
    if not session.get("access_role"):
        return jsonify({"error": "Authentication required"}), 401

    rows = excel_rows(ATTENDANCE_DB, "Attendance")
    headers = rows[0] if rows else []
    data = []
    for row in rows[1:]:
        if str(row[0] or "") == event_id:
            data.append({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
    return jsonify({"event_id": event_id, "attendee_count": len(set(str(row[2] or "") for row in rows[1:] if str(row[0] or "") == event_id)), "attendance": data})


@api.get("/members/<member_id>/attendance")
def api_member_attendance(member_id):
    if not session.get("access_role"):
        return jsonify({"error": "Authentication required"}), 401

    role = session.get("access_role")
    if role == "Member" and member_id != session.get("member_id"):
        return jsonify({"error": "You can only access your own attendance"}), 403

    rows = excel_rows(ATTENDANCE_DB, "Attendance")
    headers = rows[0] if rows else []
    data = []
    for row in rows[1:]:
        if str(row[2] or "") == member_id:
            data.append({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
    return jsonify(data)


@api.get("/merchandise")
def api_merchandise():
    if not session.get("access_role"):
        return jsonify({"error": "Authentication required"}), 401

    rows = excel_rows(MERCH_DB, "Merchandise")
    headers = rows[0] if rows else []
    data = []
    for row in rows[1:]:
        if str(row[6] or "Yes") == "Yes" or session.get("access_role") in ("Admin", "Super Admin"):
            data.append({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
    return jsonify(data)


@api.get("/payments")
def api_payments():
    if not session.get("access_role"):
        return jsonify({"error": "Authentication required"}), 401

    rows = excel_rows(MERCH_PAYMENT_DB, "Merch Payments")
    headers = rows[0] if rows else []
    data = []
    for row in rows[1:]:
        if session.get("access_role") == "Member" and str(row[1] or "") != session.get("member_id"):
            continue
        data.append({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
    return jsonify(data)
