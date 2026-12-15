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

## Important architecture note

To keep the existing feature-rich Flask routes intact while changing the persistence backend, `postgres_xlsx.py` provides a narrowly scoped, openpyxl-compatible adapter. It stores each logical sheet's header and row data in PostgreSQL JSONB and persists each mutation to PostgreSQL. This is a migration bridge, not a fully normalized relational schema. The separate workbook download feature still creates real `.xlsx` files in memory.

Because routes load and save whole sheet snapshots, the Render command deliberately uses one synchronous worker to reduce concurrent write conflicts. This compatibility storage design is suitable as a migration bridge, but is not intended for high-throughput concurrent editing; a normalized schema with transactional row-level updates is the recommended next step for scaling.
