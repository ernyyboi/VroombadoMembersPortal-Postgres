# Vroombado Members Portal (PostgreSQL)

Deployable copy of the BigBike/Vroombado members portal. Runtime application data is stored in PostgreSQL (JSONB-backed workbook-compatible snapshots); `openpyxl` is retained only for the one-time Excel import and downloadable Excel reports. Uploaded photos, QR codes, proof images, and branding assets are stored on a persistent media disk, not in Git.

## Data and privacy

- Do **not** commit the original `.xlsx` files, `.env`, account data, member photos, payment proofs, or QR uploads. The `.gitignore` excludes these.
- Existing workbook data remains in the source OfflineWebApp folder until you intentionally import it. The importer copies files into PostgreSQL and copies media to the chosen persistent media directory.
- Keep PostgreSQL credentials and `SECRET_KEY` in environment variables / Render secrets only.
- PostgreSQL is the runtime source of truth. This clone does not fall back to Excel when `DATABASE_URL` is absent.

## Import existing data

Install Python dependencies into an isolated environment, then set `DATABASE_URL` to the destination PostgreSQL database. Stop any web process connected to that database while importing. From this project directory, run:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
$env:DATABASE_URL = "<your PostgreSQL connection string>"
python import_excel_data.py --source-dir "<path-to-original-source-folder>" --media-dir ".\media"
```

On Render, create the PostgreSQL database and web service first. For a database that has already been initialized by the service with empty sheets, pass `--replace` to import the original workbooks. Do this before members begin using the deployed app, since `--replace` replaces the imported sheet data. The importer reports row counts only, not the contents of member records.

For a local PostgreSQL instance, create a virtual environment and install `requirements.txt`; set `DATABASE_URL` and a private `SECRET_KEY`, then start with `python app.py`. To create or recover a Super Admin, set both `BOOTSTRAP_ADMIN_ID` and `BOOTSTRAP_ADMIN_PASSWORD` to the desired login ID and password. On startup, the app creates or updates that account without replacing other imported accounts. Remove the bootstrap variables after confirming you can sign in; never commit them.

## Deploy on Render

1. Create a private GitHub repository and upload the contents of this folder. Review `git status` before pushing; confirm no `.xlsx`, `.env`, or uploaded media are included.
2. In Render, create a PostgreSQL database and a web service for this repository. Configure `DATABASE_URL` to the database's internal connection string, set `BIGBIKE_APP_DIR` to the mounted disk path `/var/data`, and set a private `SECRET_KEY`.
3. Wait for the first deploy to create the PostgreSQL schema. Import your existing data using the one-time importer from a trusted machine that can connect to the Render database. Set `DATABASE_URL` to the Render database's external connection string for that import session only. `--media-dir` is a path on the machine running the importer; it does not point to Render's disk. Stage media locally, then transfer those files to the web service's mounted `/var/data` directory using a secure method before users sign in. Never place the database URL or member files in GitHub.
4. After importing, set `BOOTSTRAP_ADMIN_ID` to the desired login ID and `BOOTSTRAP_ADMIN_PASSWORD` to a strong password in the web service's environment, then deploy. The startup process creates or resets that Super Admin in PostgreSQL without replacing other imported accounts.
5. Sign in with the bootstrap ID and password, then remove both bootstrap variables from the service environment.

Render's persistent disk is required because the portal stores uploaded media as files. The PostgreSQL database persists structured portal data; the disk persists user uploads across deploys. Back up both separately.

## Deploy on Google Cloud

The root `.python-version` and `project.toml` pin the Google Cloud buildpack to Python 3.13. Keep the build context at the repository root and leave the entrypoint and function target blank; the buildpack uses the root `Procfile` to start the web server. If the build still selects another runtime, set the build-time environment variable `GOOGLE_PYTHON_VERSION` to `3.13.0` and remove any conflicting value from the build configuration. Configure `DATABASE_URL` and `SECRET_KEY` as Cloud Run secrets/environment variables. Cloud Run's instance filesystem is temporary, so configure persistent media storage before relying on uploaded photos and QR images.

## Portal colors

The default palette is red, white, and black. Admins and Super Admins can choose shared accent and sidebar colors under Administration → Portal Colors, or restore the defaults. Colors must have sufficient contrast against white text. Settings are stored in PostgreSQL and apply on the login screen and portal. The light/dark toggle remains a personal browser preference.

## Content Creators

All signed-in roles can open Content Creators and visit the listed Facebook, TikTok, and Instagram profiles. Admins and Super Admins can add multiple links, refresh their photos, and remove links. Each account is added separately. The links are stored in the existing PostgreSQL workbook storage and initialized automatically on startup.

Profile usernames are shown when they can be determined from a direct profile URL. Facebook share links are resolved on save or when an owner or admin uses Refresh account, when Facebook permits it. The username is omitted if it cannot be determined; share tokens, numeric IDs and post URLs are not treated as usernames. No network request is made just to display existing cards.

Each card prefers the social profile's display name, fetched from public metadata when available. If unavailable, it uses the member's portal name (or the name entered for a standalone entry). Existing cards can be updated with Refresh account; platforms may block access or require login, so discovery is not guaranteed. A failed refresh keeps any previously saved name.

Members can open their own Edit Profile, set Content Creator to Yes, and add their Facebook, Instagram, and TikTok links. Admins and Super Admins can also manage these settings. The portal attempts to fetch the respective social account photo when links are saved. The member's portal photo (or initials) is the fallback if a photo cannot be fetched or displayed. Owners and admins can retry with Refresh photo, including for previously saved links. Social platforms may block requests, require login, return a generic image, or expire photo URLs; fetching is not guaranteed. Setting the option to No disables the fields and hides those profile-derived entries, while preserving the saved links for later. Existing standalone creator links remain separate; when a member has the same platform and URL, the member-derived card is shown instead of a duplicate. Standalone entries must be removed separately if no longer wanted.

The portal attempts to obtain a profile photo from public page metadata when a link is added or an admin refreshes it. Social platforms may block automated access, require a login, return a generic image, or expire image URLs; in those cases a placeholder is shown if the image is unavailable. Admins can upload a JPEG, PNG or WebP profile photo (up to 4 MB and 16 megapixels) when adding a link or on an existing creator card. Uploaded photos are resized and stored in PostgreSQL, so they persist across deployments without a media disk. A successful refresh replaces the uploaded photo; a failed refresh keeps it. The link still works even when no photo can be retrieved. No social-platform credentials are required.

## Important architecture note

To keep the existing feature-rich Flask routes intact while changing the persistence backend, `postgres_xlsx.py` provides a narrowly scoped, openpyxl-compatible adapter. It stores each logical sheet's header and row data in PostgreSQL JSONB and persists each mutation to PostgreSQL. This is a migration bridge, not a fully normalized relational schema. The separate workbook download feature still creates real `.xlsx` files in memory.

Because routes load and save whole sheet snapshots, the Render command deliberately uses one synchronous worker to reduce concurrent write conflicts. This compatibility storage design is suitable as a migration bridge, but is not intended for high-throughput concurrent editing; a normalized schema with transactional row-level updates is the recommended next step for scaling.
