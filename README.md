# Verification Management Platform

Starter implementation for Job Verification + Passport Verification with four operational sections (F, T&D, Z, P&D), a centralized MySQL database, section-scoped users, one initial admin account, file uploads, and unified search.

## Stack
- Frontend: React + TypeScript + Vite
- Backend: FastAPI + SQLAlchemy
- Database: MySQL 8.4
- Deployment: Docker Compose + Nginx

## Quick start
1. Copy `.env.example` to `.env` and change `SECRET_KEY` and the initial admin password.
2. Run:
   ```bash
   docker compose up --build
   ```
3. Open `http://localhost:8080`.
4. API docs: `http://localhost:8000/docs`.

The initial admin is created from `ADMIN_USERNAME` and `ADMIN_PASSWORD` in `.env`. Change the password immediately after first login.

## Important integration note
The source Job Verification and Passport Verification database names, database engines, schemas, and sample files have not yet been supplied. This starter therefore creates a new MySQL master database and a generic, extensible record model. It does **not** connect to or migrate either existing production database. Before production migration, inspect both source schemas, map their fields, test ETL in staging, reconcile duplicates, and obtain client approval.

## MySQL section tables

The database keeps the shared `verification_records` index for cross-section search and stores section-specific fields in `vt_section_records`, `g_section_records`, and `f_section_records`. Uploads, manual records, and edits synchronize to the matching section table. Existing records are backfilled into these tables when the backend starts; unknown spreadsheet columns are retained in each tables `extra_fields` JSON column.

## Current features
- JWT login and logout (client-side token removal)
- Admin can create users and assign a section and role
- Four section pages with section-specific access checks
- CSV/XLSX upload into a generic record store, with upload summary
- Unified search across Job Verification and Passport Verification records
- Passport filters for Indian state and district
- Admin activity log endpoint and dashboard summary
- Docker Compose deployment

## Roles and access
- `admin`: can manage users and access all sections and records
- `section_user`: can access only the assigned section
- Each of the four sections is intended to have 10 individual accounts (40 total); create them through the Admin > Users screen.
- This initial release creates one admin account. Add further administrators only after client approval.

## Upload format
CSV and XLSX are supported. Each row is stored as a JSON payload so the four section formats can differ while schemas are being confirmed. The first row must contain column headers. A section can upload only to its assigned section. Admin can upload to any section.

For passport records, include columns such as `state`, `district`, `record_type`, `name`, and `application_number` where available. Actual source field mapping must be agreed with the client.

## Production hardening still required
- Configure HTTPS/TLS and secure cookie/token storage appropriate to deployment.
- Add password reset and account recovery workflow.
- Add antivirus scanning and file-size/rate limits appropriate to client data.
- Add formal retention, backup, restore, audit, and disaster-recovery policies.
- Add field-level encryption/masking for sensitive identity data as required by client policy and applicable law.
- Add pagination/export controls and background processing for very large uploads.
- Replace generic JSON record model with validated source-specific mappings after schemas are received.
- Add tests, monitoring, and security review before production use.
