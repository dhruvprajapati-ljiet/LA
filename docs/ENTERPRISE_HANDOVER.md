# Enterprise handover — IR Enterprise / institutional review

Package for **code compatibility**, **security**, and **integration** review of the LJIET Attendance Portal.

## What this product is

Django web application for institute attendance, faculty marking, exam/DR workflows, SIF/admission support, risk-student mentoring, leave apply, and role-based portals (Admin/HOD, Faculty, Student, Exam roles, Admission).

## Deliverables for reviewers

| Item | Location |
|------|----------|
| Source code | This repository (`main`) |
| Dependencies | `requirements.txt` |
| Env template (no secrets) | `.env.example`, `deploy/pythonanywhere-ljiet.env.example` |
| Security posture | `docs/SECURITY.md` |
| Review checklist | `docs/IR_ENTERPRISE_REVIEW_CHECKLIST.md` |
| Feature / roles report | `docs/PROJECT_ROLE_AND_FEATURES_REPORT.md` |
| Deploy (PythonAnywhere) | `DEPLOY_PYTHONANYWHERE.md`, `PYTHONANYWHERE_DEPLOYMENT.md` |
| Database switch | `config/database.py`, `migrate_sqlite_to_postgresql` command |

## Compatibility matrix

| Requirement | Supported |
|-------------|-----------|
| Python | 3.10+ (3.10/3.11 recommended) |
| Django | 5.x |
| Database | PostgreSQL **14+** (production); SQLite (small / legacy) |
| OS | Linux (PythonAnywhere / any VPS); Windows for local dev |
| Browser | Modern Chromium / Firefox / Safari / Edge |
| HTTPS | Required in production (`DEBUG=False`) |
| Reverse proxy | nginx / PythonAnywhere / similar (sets `X-Forwarded-Proto`) |

**Not compatible without changes:** Django 5 + PostgreSQL 12 (e.g. older PA Postgres). Use Neon/Supabase or PA Postgres 14+.

## Roles (high level)

- **Admin / HOD** — department setup, uploads, reports, portal toggles  
- **Faculty** — mark attendance, mentee risk, leave, DR where enabled  
- **Student** — schedule / attendance summary  
- **Exam admin / section / dept coordinators** — exam duties & DR  
- **Admission** — pre-enrollment SIF flows  

Django admin: non-default URL path (see `config/urls.py`).

## How to run a review environment

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
# Set SECRET_KEY, DEBUG=True for local review only
python manage.py migrate
python manage.py createsuperuser
python manage.py runserver
```

For production-like review: `DEBUG=False`, PostgreSQL, HTTPS, strong `SECRET_KEY`.

## Data migration (SQLite → PostgreSQL)

```bash
# Point .env at Postgres; remove SQLITE_PATH
pip install 'psycopg[binary]>=3.1.0'
python manage.py migrate_sqlite_to_postgresql --sqlite-path db.sqlite3 --flush
```

## What IR Enterprise typically validates

1. **AuthN/AuthZ** — login, roles, CSRF, session cookies  
2. **Config hygiene** — no secrets in repo, production guards  
3. **Transport** — HTTPS, HSTS, secure cookies  
4. **Input** — upload limits, ORM usage (no raw SQL string concat in app code)  
5. **Ops** — backup, health check, deploy docs  
6. **Stack fit** — Python/Django/Postgres versions vs their standards  

## Out of scope / separate commercial items

- Full penetration test report (use their tools against a staging site)  
- SSO / LDAP / Active Directory (not built-in; can be added)  
- Multi-tenant SaaS isolation across institutes (single-institute design)  
- Mobile native apps (responsive web only)

## Version / branch to review

Prefer tag or commit on `main` after security hardening. Include commit hash in the review packet.
