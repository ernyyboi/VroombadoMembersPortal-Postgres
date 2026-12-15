# BigBike Offline WebService URLs

Base URL: `http://127.0.0.1:5000`

## Web Pages
- `/login` – Member ID login
- `/` – Dashboard
- `/profile` – Current member profile
- `/members` – Members list
- `/events` – Events
- `/events-history` – Event history with attendee counts
- `/merch` – Merchandise
- `/merch/payments` – Payment history
- `/admin` – Admin account management
- `/super-admin` – Super Admin management

## JSON WebService API
- `/api/health` – Public service status
- `/api/members` – Member records
- `/api/members/<member_id>` – One member record
- `/api/members/<member_id>/attendance` – Member attendance history
- `/api/events` – Event records
- `/api/events/<event_id>/attendance` – Event attendance history
- `/api/merchandise` – Merchandise records
- `/api/payments` – Role-filtered payment records

API endpoints that access Excel records require an active web login session.
