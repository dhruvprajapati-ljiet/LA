# IR Enterprise — compatibility & security review checklist

Use this as a shared punch-list. Mark each item Pass / Fail / N/A.

## A. Delivery package

- [ ] Source on agreed branch/commit (hash recorded)
- [ ] `requirements.txt` installs cleanly on Python 3.10+
- [ ] `.env.example` present; **no** real `.env` / passwords in git
- [ ] `docs/SECURITY.md` and `docs/ENTERPRISE_HANDOVER.md` included
- [ ] Staging URL + disposable test accounts provided (not prod passwords)

## B. Configuration & secrets

- [ ] `DEBUG=False` on staging/production review host
- [ ] `SECRET_KEY` unique, ≥40 chars, not repo default
- [ ] `ALLOWED_HOSTS` explicit (no `*`)
- [ ] `CSRF_TRUSTED_ORIGINS` includes `https://…` site origin
- [ ] DB credentials only in env; Postgres 14+ if using Postgres
- [ ] `SQLITE_PATH` absent when using Postgres

## C. Transport & cookies

- [ ] HTTPS only for review site
- [ ] `SESSION_COOKIE_SECURE` / `CSRF_COOKIE_SECURE` effective
- [ ] `HttpOnly` on session cookie
- [ ] HSTS present (or documented proxy equivalent)
- [ ] `X-Frame-Options: DENY` (or CSP frame-ancestors)
- [ ] `X-Content-Type-Options: nosniff`

## D. Authentication & authorization

- [ ] Unauthenticated `/portal/…` redirects to login
- [ ] Faculty cannot access admin-only URLs
- [ ] Student cannot access faculty mark-attendance
- [ ] Login rate limit triggers after many failures
- [ ] Password change enforces validators (min length / common password)
- [ ] Logout from UI uses POST + CSRF
- [ ] Default `/admin/` returns 404; real admin path restricted

## E. Application security

- [ ] CSRF token required on state-changing POSTs
- [ ] File upload rejects oversized / wrong-type files
- [ ] No secrets in HTML comments or client JS
- [ ] Error pages do not leak stack traces when `DEBUG=False`
- [ ] Health check `/health/` returns no sensitive data

## F. Compatibility with IR Enterprise software

- [ ] Agreed Python / Django versions match IR standard
- [ ] DB engine (Postgres) matches IR DBA standard
- [ ] Time zone `Asia/Kolkata` acceptable (or documented change)
- [ ] Excel export/import formats documented for integration
- [ ] Backup/restore procedure documented
- [ ] No hard dependency on PythonAnywhere-only APIs (app runs on standard Django)

## G. Residual / accepted risks

- [ ] SQLite concurrency limits acknowledged if still on SQLite
- [ ] Monolith view layer reviewed for new endpoints before go-live
- [ ] Patch cadence for Django / psycopg / openpyxl agreed

## Sign-off

| Role | Name | Date | Result |
|------|------|------|--------|
| IR Enterprise reviewer | | | |
| Institute owner | | | |
| Developer handover | | | |
