# Verification Management Project

## Project overview

This project is a web application for managing and searching verification records in three operational sections: **G**, **V&T**, and **F**. It provides a React workspace, a FastAPI backend, and a MySQL database. Authorized users can add records, import spreadsheets, search saved records, and manage records according to their role and section access.

The app runs as a standalone verification workspace. It does not currently connect to an external production database or perform identity checks against an external authority.

## Main capabilities

- Sign in with a username and password.
- Assign section access to user accounts; administrators can access all sections.
- Add records through section-specific forms.
- Generate a system identifier when the relevant ID field is left empty:
  - V&T: `ID NO` (stored as the application number)
  - F: `Reference No.`
  - G: `ID Number`
- Import CSV and XLSX files with a spreadsheet preview. XLSX workbooks can contain recognized G, V&T, and F sheets.
- Add new records or bulk-update matched records from uploads.
- Search records by names and available ID, application, and record fields, with pagination.
- Edit and delete records according to access rules. Section users can submit deletion requests for administrator review; administrators can approve or reject requests and restore deleted records.
- View upload history and administrator summaries.

## Technology

| Area | Technology |
| --- | --- |
| Frontend | React, TypeScript, Vite, lucide-react |
| Backend | Python 3.12, FastAPI, SQLAlchemy, Pydantic |
| Database | MySQL 8.4 |
| Spreadsheet support | openpyxl (XLSX), Python CSV reader |
| Containers and web server | Docker Compose, Nginx |
| Authentication | JWT bearer tokens; passwords are hashed with bcrypt |

## Project layout

```text
verification-management/
├── backend/
│   ├── app/
│   │   ├── main.py          # API routes, uploads, record workflows
│   │   ├── models.py        # SQLAlchemy database models
│   │   ├── schemas.py       # Request and response schemas
│   │   ├── security.py      # JWT and access control
│   │   ├── config.py        # Environment-based settings
│   │   └── database.py      # SQLAlchemy connection and sessions
│   ├── Dockerfile
│   └── requirements.txt
├── frontend/
│   ├── src/App.tsx          # Workspace pages and frontend workflows
│   ├── src/styles.css       # Application styles
│   ├── public/              # Excel upload templates
│   ├── Dockerfile
│   └── nginx.conf           # Frontend and API reverse proxy
├── docker-compose.yml
├── .env.example
├── seed_fake_records.sql    # Optional sample data; not production data
└── README.md
```

## Run the application with Docker Compose

Requirements: Docker Desktop (or Docker Engine) with Docker Compose enabled.

1. Open a terminal in the `verification-management` directory.
2. Copy `.env.example` to `.env`.
3. Replace every placeholder in `.env`. Use a unique random `SECRET_KEY` (at least 32 characters), `ADMIN_PASSWORD` (16–72 characters), and separate `MYSQL_PASSWORD` and `MYSQL_ROOT_PASSWORD` values (at least 24 each). Keep bcrypt passwords at or below 72 UTF-8 bytes. URL-encode the application password in `DATABASE_URL`. Keep `APP_ENV=production` and set `TRUSTED_HOSTS` and `CORS_ORIGINS` to the actual hostnames and HTTPS origins.
4. Start the services:

   ```bash
   docker compose up --build
   ```

5. Open the web app at [http://localhost:8080](http://localhost:8080). The default bind address is loopback, so other computers cannot reach it.

The backend creates the database tables at startup and creates the configured initial administrator if that username does not already exist.

### Service URLs

| Service | URL |
| --- | --- |
| Web application | `http://localhost:8080` |
| API health | `http://localhost:8000/api/health` |
| API documentation | Development only; disabled when `APP_ENV=production` |

### Useful Docker commands

```bash
docker compose up --build       # Build and start all services
docker compose logs -f          # Follow service logs
docker compose down             # Stop services; keep the database volume
docker compose down -v          # Stop services and delete the database volume
```

`docker compose down -v` permanently removes the local MySQL data volume. Use it only when you intend to reset that local database.

## Configuration

Set values in `.env` (start from `.env.example`):

| Variable | Purpose |
| --- | --- |
| `MYSQL_DATABASE` | Database name created by the MySQL container |
| `MYSQL_USER`, `MYSQL_PASSWORD` | Application database credentials |
| `MYSQL_ROOT_PASSWORD` | MySQL root password |
| `DATABASE_URL` | SQLAlchemy connection string; use the same app password as above |
| `SECRET_KEY` | Secret used to sign JWT access tokens; set a long, random value |
| `ACCESS_TOKEN_EXPIRE_MINUTES` | Login token lifetime (default example: 60 minutes) |
| `ADMIN_USERNAME`, `ADMIN_PASSWORD` | Initial administrator credentials |
| `CORS_ORIGINS` | Allowed browser origins, comma separated |
| `TRUSTED_HOSTS` | Allowed Host header values |
| `APP_ENV` | Set to `production` to require strong credentials and disable API docs |
| `APP_BIND_ADDRESS` | Host interface for published ports; defaults to `127.0.0.1` |
| `MAX_UPLOAD_MB` | Maximum accepted upload size (default example: 20 MB) |

The application uses `.env` values inside the backend container. Do not commit real credentials or production data. `.env` is ignored by Git. Changing `MYSQL_PASSWORD` in `.env` alone does not change the password in an already initialized MySQL volume; change the MySQL account password first, then update both `MYSQL_PASSWORD` and `DATABASE_URL` and recreate the backend. Changing `MYSQL_ROOT_PASSWORD` in `.env` also does not reset an existing MySQL root account.

The backend and MySQL are on separate private Docker networks, and MySQL has no published host port. The backend container runs as a non-root user with a read-only filesystem. The frontend applies browser security headers and throttles login requests. Section users can search records across all sections; record reads, updates, and deletion requests remain restricted by role and section permissions.

Production startup rejects missing or weak secrets and mismatched database credentials. Changing `ADMIN_PASSWORD` in `.env` does not change the password hash for an administrator already stored in MySQL; use the password-change flow or reset that account through a controlled database operation. Rotate any sample credentials already used by an existing installation.

## Accounts and access

- **Administrator:** can create and disable section users, upload or add records in any section, access administration screens, and review deletion requests.
- **Section user:** is assigned one section and is restricted to that section for section-scoped record operations.
- User accounts are created in **User Management** by an administrator. Temporary passwords must be 16–72 characters. Every user can change their password from **Change Password**.
- The target account plan is 10 users per section (30 section users total). This is an operational target, not a limit automatically enforced by the application.
- The initial administrator is created from the configured environment values on first startup. Changing those values later does not automatically change an existing administrator's password.

## Records and identifiers

Records are stored in a shared `verification_records` table for cross-section search. The database also has section-specific tables (`vt_section_records`, `g_section_records`, and `f_section_records`) that are synchronized with the shared records. Additional spreadsheet fields are preserved in JSON fields.

When an ID is generated, the format is `VMR-` followed by the database record ID padded to eight digits, for example `VMR-00000042`. The value is written to the section's relevant ID field as listed under Main capabilities. V&T date-of-birth entry accepts a date or an age; age input is converted to an estimated date of birth.

## Add and edit records

Use **Add Record** and choose the operational section. A person's name is required; most other fields are optional. For V&T, use the **Update existing V&T record** panel to find a saved record by ID NO, full name, or Aadhaar number, select the result, and save edits.

## Spreadsheet uploads

1. Open **Excel Upload** and choose a section and upload action (**Add new records** or **Bulk update**).
2. Download the matching template in the page when needed. The templates are in `frontend/public/` (`g-upload-template.xlsx`, `vt-upload-template.xlsx`, and `f-upload-template.xlsx`).
3. Select a `.csv` or `.xlsx` file. The first row must contain column headers. XLSX preview recognizes sheets named for G, V&T, or F.
4. Review the preview and confirm the upload. Rows without a name are skipped. Unknown fields are retained with the record.

Bulk update matches existing records using section-specific identifiers and names; blank cells leave existing values unchanged. Confirm the preview before applying the update. Uploads are limited by `MAX_UPLOAD_MB`.

The `intelligence-index-3-section-template.xlsx` file is a combined workbook template. Check the sheet names and field headings against the target data before using it for an operational import.

## Search and deletion workflows

- **Intelligence Index Search** supports one search term or bulk search with one term per line. Results are paginated; bulk results are deduplicated by record ID.
- Search uses saved record fields and spreadsheet payload fields. A result can be opened to view its details; permitted users can edit or request deletion from the result.
- Deleting a record marks it as deleted so it is excluded from ordinary search. A section user may submit a reasoned deletion request. Administrators can approve or reject requests and restore deleted records.
- Upload History lists recent upload batches and their imported/failed row counts.

## API reference

The interactive API schema is available at `/docs`. Main routes include:

| Method and route | Purpose |
| --- | --- |
| `POST /api/auth/login` | Sign in and receive a bearer token |
| `GET /api/auth/me` | Get the signed-in user |
| `POST /api/auth/change-password` | Change the signed-in user's password |
| `GET /api/search` | Search and paginate records |
| `POST /api/records` | Create a record |
| `GET /api/records/{record_id}` | Read one record |
| `PATCH /api/records/{record_id}` | Edit a record |
| `DELETE /api/records/{record_id}` | Soft-delete a record with a reason |
| `POST /api/records/{record_id}/deletion-request` | Request deletion for administrator review |
| `POST /api/uploads` | Preview or process a CSV/XLSX upload |
| `GET /api/uploads` | Get upload history |
| `GET /api/admin/summary` | Get the administrator dashboard summary |
| `/api/admin/users`, `/api/admin/deleted-records`, `/api/admin/deletion-requests` | Administrator user and deletion workflows |
| `GET /api/health` | Health check |

Protected routes require `Authorization: Bearer <token>`. Administrator routes require the administrator role; section data operations enforce section access.

## Local frontend development

The frontend can be run outside Docker for UI work:

```bash
cd frontend
npm install
npm run dev
```

Vite serves the frontend at `http://localhost:5173`. The backend and database must also be running, and the configured CORS origins must include the Vite origin. To create the production frontend bundle, run `npm run build` in `frontend`.

## Data and deployment notes

- MySQL persists in the named `mysql_data` Docker volume.
- `seed_fake_records.sql` contains fake sample records. Inspect the script before importing; do not treat it as an official data source.
- Existing external databases are not connected or migrated by this project. Validate source schemas, field mappings, duplicate handling, and migration results in a staging environment before importing real data.
- The app does not verify records with an outside authority; search results reflect the data entered or uploaded into this application's database.
- Authentication tokens are stored by the frontend in browser local storage. Content Security Policy reduces script-injection risk but does not make local storage equivalent to an HttpOnly session cookie.
- This Compose setup does not encrypt MySQL data or backups at rest. Use encrypted host disks and encrypted backups, verify restores, and terminate public traffic at a trusted HTTPS reverse proxy before storing real identity data.
- No application can guarantee that it will never be hacked. Keep Docker, operating systems, and dependencies patched; restrict network access; rotate credentials; and arrange an independent security review before production use.

## Checks

Frontend production build:

```bash
cd frontend
npm run build
```

The repository does not currently define a backend or frontend automated test suite.
