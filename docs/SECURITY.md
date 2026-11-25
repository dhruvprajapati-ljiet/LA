# Security posture — LJIET Attendance Portal

This document is for **IR Enterprise / third-party security & compatibility review**.

## Stack

| Layer | Technology |
|--------|------------|
| Framework | Django 5.x |
| Auth | Django auth + role profile (`UserRole`) |
| DB | SQLite (dev/legacy) or PostgreSQL 14+ (recommended production) |
| Web | HTTPS reverse proxy (e.g. PythonAnywhere) + gunicorn/uWSGI |
| Static | WhiteNoise |
| Secrets | Environment / `.env` (never committed) |

## Authentication & session

- Portal routes under `/portal/` require an authenticated session (`PortalAuthRequiredMiddleware`).
- Role checks on views (`user_can_admin`, `user_can_faculty`, exam roles, admission, student).
- Django admin is **not** at `/admin/` (that path returns 404). Admin lives at a non-default path (`/dhoni/`).
- Login / admission login: **rate-limited** (per IP + username) after repeated failures.
- Password change: rate-limited; uses Django `validate_password`; does **not** reveal whether a username exists.
- Password policy: min length **10** (configurable via `PASSWORD_MIN_LENGTH`), similarity / common / numeric validators.
- Sessions: `HttpOnly`, `SameSite=Lax`, secure cookies when `DEBUG=False`, default 8h lifetime with sliding save (`SESSION_SAVE_EVERY_REQUEST`).
- Logout uses **POST + CSRF** from the main navbar (GET still accepted for compatibility).

## CSRF / XSS / clickjacking

- `CsrfViewMiddleware` enabled globally.
- Templates use `{% csrf_token %}` on forms; AJAX uses CSRF cookie / header where needed.
- Production: `X_FRAME_OPTIONS=DENY`, `SECURE_CONTENT_TYPE_NOSNIFF`, HSTS (configurable), `Referrer-Policy`, `Permissions-Policy`.
- Django template auto-escaping is on by default.

## Secrets & configuration

- Production **requires** a strong `SECRET_KEY` (≥40 chars; not the repo default) when `DEBUG=False`.
- `ALLOWED_HOSTS` must not be `*` when `DEBUG=False`.
- `.env` / credentials CSV exports / DB dumps must stay out of git (see `.gitignore`).
- Email / WhatsApp / Postgres passwords only via environment variables.

## Uploads

- Upload size defaults capped at **10 MB** (`DATA_UPLOAD_MAX_MEMORY_SIZE` / `FILE_UPLOAD_MAX_MEMORY_SIZE`).
- Excel/CSV uploads are restricted by extension and parsed server-side (openpyxl / csv); not executed as code.
- Media files are served by Django **only when `DEBUG=True`**. Production must use the reverse proxy / authenticated handlers as deployed.

## Data isolation (application level)

- Faculty scoped to working department / mentees where applicable.
- Admin/HOD scoped by department assignment.
- Exam coordinator roles forced to pick academic-semester context when required.
- Risk / SIF / attendance exports follow the same role guards as the UI.

## Logging & monitoring

- Application logs to console (INFO).
- Health endpoint: `GET /health/` → `{"status":"ok"}` (no secrets).
- Failed logins share a generic error message (no user enumeration).

## Recommended production checklist

1. `DEBUG=False`
2. Strong unique `SECRET_KEY`
3. Explicit `ALLOWED_HOSTS` + `CSRF_TRUSTED_ORIGINS` (HTTPS)
4. PostgreSQL 14+ (not multi-worker SQLite for heavy concurrent writes)
5. TLS terminated at proxy; `SECURE_SSL_REDIRECT=true`
6. Rotate email / WhatsApp / DB credentials; no shared default passwords
7. Restrict who can access Django admin path and host OS accounts
8. Regular backups (`pg_dump` or SQLite backup scripts) stored off-box
9. Keep `pip` packages updated (`requirements.txt`)

## Known residual risks (honest)

- Large monolith `core/views.py` — high surface area; role checks are per-view (must stay disciplined on new endpoints).
- SQLite under multi-worker load can still lock; migrate to PostgreSQL for enterprise concurrency.
- Third-party Excel/PDF libraries inherit their own CVEs — pin and update regularly.
- No WAF / CAPTCHA by default; rate limits are application-level (cache).

## Contact for review

Provide reviewers: this file, `docs/ENTERPRISE_HANDOVER.md`, `docs/IR_ENTERPRISE_REVIEW_CHECKLIST.md`, `.env.example`, and a staging URL with test accounts (not production passwords).
