BASE_URL = "http://127.0.0.1:5000"

URLS = {
    "login": BASE_URL + "/login",
    "dashboard": BASE_URL + "/",
    "members": BASE_URL + "/members",
    "member_profile": BASE_URL + "/profile",
    "events": BASE_URL + "/events",
    "events_history": BASE_URL + "/events-history",
    "attendance": BASE_URL + "/events/<event_id>/attendance",
    "merchandise": BASE_URL + "/merch",
    "payment_history": BASE_URL + "/merch/payments",
    "api_health": BASE_URL + "/api/health",
    "api_members": BASE_URL + "/api/members",
    "api_events": BASE_URL + "/api/events",
    "api_merchandise": BASE_URL + "/api/merchandise",
    "api_payments": BASE_URL + "/api/payments"
}
