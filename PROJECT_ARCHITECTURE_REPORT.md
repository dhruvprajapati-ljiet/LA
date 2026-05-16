# PROJECT_ARCHITECTURE_REPORT.md

**Project:** LJIET Attendance / Institute ERP (Django)  
**Generated:** Architecture survey of repository layout, routing, templates, models, middleware, signals, and major subsystems.  
**Note:** `core/views.py` is very large (~21k+ lines); view-level call graphs are described by **layer and representative chains**, not every internal helper. There is **no Streamlit** code in this repository (search confirms zero references).

---

## Table of contents

1. [Applications](#1-applications)  
2. [URL routing](#2-url-routing)  
3. [URL → View mapping](#3-url--view-mapping)  
4. [View → Template mapping](#4-view--template-mapping)  
5. [View → Model & utilities (patterns)](#5-view--model--utilities-patterns)  
6. [Forms](#6-forms)  
7. [Template inheritance](#7-template-inheritance)  
8. [AJAX / JSON API](#8-ajax--json-api)  
9. [Database & relationships](#9-database--relationships)  
10. [Middleware](#10-middleware)  
11. [Signals](#11-signals)  
12. [Authentication flow](#12-authentication-flow)  
13. [Attendance module architecture](#13-attendance-module-architecture)  
14. [Timetable generation architecture](#14-timetable-generation-architecture)  
15. [Faculty blocking / gating](#15-faculty-blocking--gating)  
16. [Excel & binary output workflow](#16-excel--binary-output-workflow)  
17. [Streamlit migrated logic](#17-streamlit-migrated-logic)  
18. [Dependency graph](#18-dependency-graph)  
19. [Function call hierarchy (conceptual)](#19-function-call-hierarchy-conceptual)  
20. [App interaction flow](#20-app-interaction-flow)  
21. [Page chains: URL → View → Template → Models → Utilities → Output](#21-page-chains-url--view--template--models--utilities--output)  
22. [Mermaid diagrams](#22-mermaid-diagrams)  
23. [Hierarchical flow trees](#23-hierarchical-flow-trees)  
24. [Dependency tables](#24-dependency-tables)  
25. [Scripts & maintenance](#25-scripts--maintenance)  

---

## 1. Applications

### 1.1 `INSTALLED_APPS` (project-specific)

| App | Module | Responsibility |
|-----|--------|----------------|
| **accounts** | `accounts` | `UserRole`, login/logout/role redirect, password change |
| **core** | `core.apps.CoreConfig` | All domain models, portal views, admission, exam coordination, SIF, PDF helpers |

### 1.2 Django contrib (bundled)

`admin`, `auth`, `contenttypes`, `sessions`, `messages`, `staticfiles`.

### 1.3 `core` Python modules (non-model “apps” within package)

| Module | Role |
|--------|------|
| `views.py` | Main admin / faculty / student / exam-admin HTTP views |
| `admission_views.py` | Pre-enrollment admission SIF drafts |
| `exam_coordination_views.py` | Exam section + department exam parent/child + faculty exam duties |
| `paper_duty_views.py` | Paper checking & setting phases, credits |
| `dr_facilities_views.py` | DR facilities dashboard & exports |
| `section_credit_views.py` | Section credit + overall faculty reports |
| `context_processors.py` | Sidebar + `is_super_admin`, faculty flags |
| `middleware.py` | Portal auth, faculty dept, semester, exam context |
| `semester_scope.py` | Institute semester scoping for admins |
| `faculty_scope.py` | Faculty working department & memberships |
| `schedule_utils.py` | Versioned `ScheduleSlot` resolution by date |
| `sif_*.py`, `sif_pdf.py`, `sif_template.py`, `sif_d2d_excel_import.py` | SIF structure, PDF, Excel import |
| `exam_admin_analytics.py` | Exam admin analytics helpers |
| `subject_merge.py`, `student_marks_utils.py`, `risk_policy.py`, … | Focused utilities |

---

## 2. URL routing

### 2.1 Root (`config/urls.py`)

| Path | Include / handler |
|------|-------------------|
| `health/` | `health_check` → JSON |
| `admin/` | Django admin |
| `portal/` | `include('core.urls')` — **all portal features** |
| `''` | `include('accounts.urls')` — login, logout, role redirect |

### 2.2 Accounts (`accounts/urls.py`)

| Path | Name | View |
|------|------|------|
| `''` | `role_redirect` | `views.role_redirect` |
| `login/` | `login` | `views.login_view` |
| `login/admission/` | `admission_login` | `views.admission_login_view` |
| `logout/` | `logout` | `views.logout_view` |
| `change-password/` | `change_password` | `views.change_password_view` |

### 2.3 Core (`core/urls.py`)

- **274** resolvable routes under the `portal/` prefix (verified via Django URL resolver).  
- **Machine-readable map:** `docs/PORTAL_URLS.tsv` — columns: `pattern`, `url_name`, `view_callable`  
  - Regenerate: `python scripts/list_django_urls.py --portal-only | Out-File docs/PORTAL_URLS.tsv -Encoding utf8` (PowerShell) or redirect stdout on Unix.  
- **Source definitions:** `core/urls.py` (still the authoritative place to add routes).  
- Legacy regex helper: `scripts/dump_url_routes.py` (optional; can miss multiline `path()`).

**Prefix groups (under `/portal/`):**

| Prefix | View modules |
|--------|----------------|
| `''`, `home/` | `views` |
| `admission/...` | `admission_views` |
| `admin/...` | `views` (bulk) |
| `exam-admin/...` | `views` |
| `exam-section/...` | `exam_coordination_views` |
| `exam-dr/...` | `dr_facilities_views`, `paper_duty_views`, `section_credit_views` |
| `exam-dept/...` | `exam_coordination_views` |
| `faculty/...` | `views` + `exam_coordination_views` (exam duties) |
| `student/...`, `student-dashboard/` | `views` |

---

## 3. URL → View mapping

**Rule:** `GET https://host/portal/<route>` → function in third column of `core/urls.py` (or `accounts/urls.py`).

**Examples:**

| URL (relative to `/portal/`) | View function |
|------------------------------|---------------|
| `admin-dashboard/` | `views.admin_dashboard` |
| `faculty/attendance/` | `views.faculty_attendance_entry` |
| `faculty/attendance/save/` | `views.faculty_attendance_save` |
| `admin/upload-timetable/` | `views.upload_timetable` |
| `exam-section/` | `exam_coordination_views.exam_section_dashboard` |
| `admission/` | `admission_views.admission_dashboard` |

Full enumeration: **`core/urls.py`**.

---

## 4. View → Template mapping

### 4.1 Automated template extraction

Run:

```bash
python scripts/architecture_scan.py
```

This lists `render(request, '...')` / `render_to_string('...')` strings per `core/*.py` file.

### 4.2 Summary counts (from scan)

| Module | Distinct template strings (approx.) |
|--------|-------------------------------------|
| `views.py` | 89 |
| `admission_views.py` | 9 |
| `exam_coordination_views.py` | 15 |
| `paper_duty_views.py` | 7 |
| `section_credit_views.py` | 2 |
| `dr_facilities_views.py` | 1 |
| `sif_pdf.py` | 1 (PDF HTML) |
| `accounts/views.py` | `accounts/login.html`, `accounts/admission_login.html`, `accounts/change_password.html` |

Many views return **`HttpResponse` (Excel/PDF/CSV)** or **`redirect()`** only — no template.

---

## 5. View → Model & utilities (patterns)

### 5.1 Typical imports in `core/views.py`

- **Models:** `Department`, `Batch`, `Subject`, `Faculty`, `Student`, `ScheduleSlot`, `TermPhase`, `FacultyAttendance`, `ExamPhase`, `StudentMark`, `StudentSifRecord`, `AdmissionYear`, … (see `from .models import (` block at top of `views.py`).  
- **Auth / roles:** `accounts.models.UserRole`, helpers `user_can_admin`, `user_can_faculty`, `get_faculty_user`, `get_admin_department`, `is_super_admin`, …  
- **Scope:** `core.semester_scope`, `core.faculty_scope`  
- **Schedule:** `core.schedule_utils.get_effective_slots_for_date`  
- **SIF:** `core.sif_pdf`, `core.sif_template`, `sif_*_excel_import` modules  
- **Excel:** `openpyxl` (`Workbook`, styles) inline in views  

### 5.2 “View → Model” is many-to-many

Most list/create views touch **`Department`** as scope, then **`Batch` / `Subject` / `Faculty` / `Student`** CRUD. Attendance views center on **`FacultyAttendance`** + **`ScheduleSlot`**. Marks views on **`ExamPhase`**, **`ExamPhaseSubject`**, **`StudentMark`**. Exam coordination on **`DepartmentExamProfile`**, **`SupervisionDuty`**, **`PaperCheckingPhase`**, etc.

---

## 6. Forms

- **No project-level `forms.py`** files were found (no `**/forms.py` in repo).  
- **Input handling:** almost exclusively **`request.POST` / `request.GET` / `request.FILES`** in function-based views, plus manual validation.  
- **Model forms:** not used as a separate layer; templates use HTML fields bound by view context (e.g. `form_type`, `obj`, `department`).

---

## 7. Template inheritance

### 7.1 Roots

| Template | Role |
|----------|------|
| `templates/base.html` | Global shell: Bootstrap, sidebar from context processor, main content `{% block content %}` |

### 7.2 Second-level bases

| Template | Extends |
|---------|---------|
| `core/admin/base_admin.html` | `base.html` |
| `core/admission/base.html` | `base.html` |
| `core/exam_portal_base.html` | (exam section / exam dept / paper / DR UIs) |

### 7.3 Typical leaf pages

- `core/admin/*.html` → usually `{% extends 'core/admin/base_admin.html' %}`  
- `core/faculty/*.html`, `core/student/*.html` → often `{% extends 'base.html' %}`  
- `core/admission/*.html` → `{% extends 'core/admission/base.html' %}`  
- Exam coordination / paper / DR → `{% extends 'core/exam_portal_base.html' %}`  

---

## 8. AJAX / JSON API

| URL name | Path (under `/portal/`) | View | Response |
|----------|-------------------------|------|----------|
| `faculty_doubt_students_data` | `faculty/doubt-solving/students.json` | `faculty_doubt_students_data` | `JsonResponse` |
| `faculty_project_students_data` | `faculty/project-solving/students.json` | `faculty_project_students_data` | `JsonResponse` |

**Other “API-like” behavior:** many endpoints return **files** (Excel/PDF) or **redirects** after POST; not REST JSON except above.

---

## 9. Database & relationships

### 9.1 Entity graph (core models — abbreviated)

```mermaid
erDiagram
    InstituteSemester ||--o{ Department : contains
    Department ||--o{ Batch : has
    Department ||--o{ Subject : has
    Department ||--o{ Faculty : has
    Department ||--o{ Student : has
    Department ||--o{ ScheduleSlot : schedules
    Faculty ||--o| User : user
    Student ||--o| User : user
    Faculty ||--o{ FacultyAttendance : marks
    Batch ||--o{ FacultyAttendance : for_batch
    Faculty ||--o{ FacultyDepartmentMembership : extra_depts
    Department ||--o{ TermPhase : phases
    Department ||--o{ ExamPhase : exams
    ExamPhase ||--o{ ExamPhaseSubject : subjects
    ExamPhaseSubject ||--o{ StudentMark : marks
    Student ||--o| StudentSifRecord : sif
    AdmissionYear ||--o{ AdmissionSifDraft : drafts
```

### 9.2 `accounts.UserRole`

- `OneToOne` → `User`  
- `ForeignKey` → `core.Department` (optional, for departmental admin)  
- `ForeignKey` → `core.InstituteSemester` (`managed_institute_semester`, optional)  
- `ForeignKey` → `core.AdmissionYear` (`admission_year`, for admission role)  

### 9.3 Versioned timetable

`ScheduleSlot` rows are versioned by **`effective_from`** (date). **`get_effective_slots_for_date`** returns only slots for the **max `effective_from` ≤ target date** for that department — no mixing versions.

---

## 10. Middleware

Order in `config/settings.py`:

| # | Class | Purpose |
|---|--------|---------|
| 1 | `SecurityMiddleware` | Django security headers |
| 2 | `WhiteNoiseMiddleware` | Static files in prod |
| 3 | `SessionMiddleware` | Sessions |
| 4 | `CommonMiddleware` | URL normalization, etc. |
| 5 | `CsrfViewMiddleware` | CSRF |
| 6 | `AuthenticationMiddleware` | `request.user` |
| 7 | **`PortalAuthRequiredMiddleware`** | Unauthenticated users **cannot access `/portal/`** — redirect to login |
| 8 | **`CoordinatorExamContextMiddleware`** | Dept exam parent/child must pick context (redirect to select pages) |
| 9 | **`FacultyWorkingDepartmentMiddleware`** | Sets `request.faculty_working_department` |
| 10 | **`InstituteSemesterMiddleware`** | Sets `request.active_institute_semester` |
| 11 | `MessageMiddleware` | Flash messages |
| 12 | `XFrameOptionsMiddleware` | Clickjacking |

---

## 11. Signals

**Registered in** `core/apps.py` → `ready()` imports `core.signals`.

| Signal | Sender | Handler |
|--------|--------|---------|
| `post_save` | `Faculty` | `faculty_sync_primary_department_membership` — ensures `FacultyDepartmentMembership` for primary dept (and canonical duplicate) |
| `post_delete` | `FacultyAttendance` | `faculty_attendance_delete_combine_cache` — deletes matching `FacultyCombineDrCache` rows |
| `connection_created` | DB connection | `sqlite_connection_pragmas` — WAL, `busy_timeout` for SQLite |

---

## 12. Authentication flow

```mermaid
sequenceDiagram
    participant U as Browser
    participant A as accounts.urls
    participant M as PortalAuthRequiredMiddleware
    participant R as role_redirect
    participant C as core dashboard

    U->>A: POST /login/
    A->>A: authenticate + login()
    U->>R: GET / (role_redirect)
    R->>C: redirect by UserRole.role
    U->>M: GET /portal/...
    M->>M: reject if not authenticated
```

- **`UserRole`** drives destination (`accounts/views.py` `role_redirect`).  
- **Superuser/staff** without `UserRole` → admin dashboard.  
- **`/portal/*`** requires session (`PortalAuthRequiredMiddleware`).

---

## 13. Attendance module architecture

### 13.1 Data

- **`FacultyAttendance`:** per `(faculty, date, batch, lecture_slot)` stores **comma-separated absent roll numbers** + JSON/text absent reasons.  
- **`LectureCancellation`**, **`ExtraLecture`**, **`ExtraLectureRequest`**, **`LectureAdjustment`**, **`LectureMerge`:** modify effective “what happened” for a slot/day.  
- **`FacultyCombineDrCache`:** derived cache for DR weekly combine reporting (updated on save/delete).

### 13.2 Faculty save pipeline

1. `faculty_attendance_entry` — builds context from **`get_effective_slots_for_date`** + term phase + faculty’s portal IDs.  
2. **`_faculty_portal_guard_redirect`** — blocks if department disabled feature (`faculty_portal_feature_allowed`).  
3. **`faculty_attendance_save`** — checks **`_is_attendance_locked_for_date`**, then `update_or_create` **`FacultyAttendance`**, then **`sync_faculty_combine_cache_for_attendance`**.  
4. Uses **`_retry_on_sqlite_lock`** for SQLite contention.

### 13.3 Admin overrides

- **`admin_manual_attendance`** / `_save` — same `FacultyAttendance` model.  
- **`attendance_lock_setting`** + **`HODWeekLock`** — governance (lock windows).

---

## 14. Timetable generation architecture

### 14.1 Manual CRUD

- **`schedule_list` / `schedule_add` / `schedule_edit` / `schedule_delete`:** direct **`ScheduleSlot`** rows with `effective_from` (defaults to “now” on add in `schedule_add`).

### 14.2 Excel import (`upload_timetable`)

1. Admin selects department + optional **replace** + **effective date**.  
2. **`openpyxl.load_workbook`** — prefers sheet names like `TT-CLASSWISE`, else active sheet.  
3. Parses header row (batch names) and rows (day, time, cell text “faculty / subject”).  
4. **`Faculty.objects.get_or_create`**, **`Subject.objects.get_or_create`**, **`ScheduleSlot.objects.get_or_create`** per cell with same **`effective_from`**.  
5. Renders **`core/admin/upload_timetable.html`** with import summary.

### 14.3 Runtime resolution

- **`schedule_utils.get_effective_slots_for_date(dept, date)`** used by attendance / dashboards so **only the active timetable version** applies.

---

## 15. Faculty blocking / gating

| Mechanism | Where | Effect |
|-----------|--------|--------|
| **`faculty_portal_enabled`** | `Department` | If false, faculty cannot use portal for that dept (middleware sets working dept `None` path in practice + messages). |
| **`faculty_portal_feature_allowed` / `_faculty_portal_guard_redirect`** | `views.py` | Per-URL map to `Department.faculty_show_*` booleans — redirect to dashboard with error if off. |
| **`_is_attendance_locked_for_date`** | `views.py` | Blocks faculty save when locked. |
| **`PortalAuthRequiredMiddleware`** | `middleware.py` | Blocks all `/portal/` if not logged in. |

---

## 16. Excel & binary output workflow

### 16.1 Pattern

1. View builds **`openpyxl.Workbook()`** or reads template.  
2. Populates rows (often large loops over querysets).  
3. Returns **`HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')`** with `Content-Disposition: attachment`.  
4. Some flows use **`BytesIO`** + `save()` then response write.

### 16.2 PDF (SIF / admission)

- **`render_to_string`** HTML templates → **`xhtml2pdf`** / `sif_pdf` helpers → **`HttpResponse` PDF bytes** (see `core/sif_pdf.py`, `admission_views`).

### 16.3 CSV

- Example: `faculty_sif_students_export_csv` — streaming text/csv response.

---

## 17. Streamlit migrated logic

**None.** Repository contains **no Streamlit** imports or files. Any “migrated logic” would live as plain Python modules under `core/` (e.g. analytics helpers) without Streamlit coupling.

---

## 18. Dependency graph

```mermaid
graph TD
    subgraph Django["Django 5.x"]
        ORM[ORM]
        Auth[Django Auth]
        Admin[Django Admin]
    end

    subgraph Apps["Project apps"]
        ACC[accounts]
        CORE[core]
    end

    subgraph CorePkg["core package"]
        V[views.py]
        AV[admission_views.py]
        EC[exam_coordination_views.py]
        PD[paper_duty_views.py]
        DF[dr_facilities_views.py]
        SC[section_credit_views.py]
        MS[models.py]
        MW[middleware.py]
        CP[context_processors.py]
        SU[schedule_utils.py]
        SS[semester_scope.py]
        FS[faculty_scope.py]
    end

    ACC --> Auth
    CORE --> ORM
    V --> MS
    V --> SU
    V --> SS
    V --> FS
    AV --> MS
    EC --> MS
    PD --> MS
    DF --> MS
    SC --> MS
    MW --> SS
    CP --> FS
```

### 18.1 Python packages (`requirements.txt`)

| Package | Use |
|---------|-----|
| `Django>=5.0` | Framework |
| `openpyxl>=3.1.0` | Excel read/write |
| `xhtml2pdf>=0.2.15` | PDF generation |
| `python-dotenv` | `.env` |
| `gunicorn` | WSGI server |
| `whitenoise` | Static |

---

## 19. Function call hierarchy (conceptual)

```
HTTP Request
  → Middleware chain (auth, faculty dept, semester, exam context)
    → URL resolver → View callable
      → Permission guard (user_can_admin / user_can_faculty / role checks)
      → Scope resolution (get_admin_department / get_faculty_working_department)
      → Query ORM (models.*)
      → Utilities (schedule_utils, semester_scope, sif_*, risk_policy, …)
      → Response: render() | HttpResponse(file) | JsonResponse | redirect()
```

---

## 20. App interaction flow

```mermaid
flowchart LR
    subgraph accounts["accounts"]
        UR[UserRole]
        LG[login / logout]
    end

    subgraph core["core"]
        MS[models]
        VW[views]
    end

    LG -->|sets session user| VW
    UR -->|role_profile.role| VW
    VW -->|CRUD| MS
```

- **`accounts`** never imports heavy `core` models in `models.py` (uses string `'core.Department'` FK).  
- **`core`** imports **`accounts.models.UserRole`** in views and permission helpers.

---

## 21. Page chains: URL → View → Template → Models → Utilities → Output

Below: **representative HTML pages**. Binary/redirect-only routes follow the same view layer but **Output = file/redirect**.

| URL (`/portal/...`) | View | Template | Primary models | Key utilities | Output |
|---------------------|------|----------|----------------|---------------|--------|
| `admin-dashboard/` | `admin_dashboard` | `core/admin/dashboard.html` | `Department`, `Batch`, `Faculty`, `Student`, `AdmissionYear` | `departments_for_admin_request`, `is_super_admin` | HTML |
| `faculty/attendance/` | `faculty_attendance_entry` | `core/faculty/attendance_entry.html` | `Faculty`, `FacultyAttendance`, `ScheduleSlot`, `TermPhase` | `get_effective_slots_for_date`, `_faculty_portal_guard_redirect` | HTML |
| `faculty/attendance/save/` | `faculty_attendance_save` | — (redirect) | `FacultyAttendance` | `_is_attendance_locked_for_date`, `sync_faculty_combine_cache_for_attendance`, `_retry_on_sqlite_lock` | Redirect |
| `admin/upload-timetable/` | `upload_timetable` | `core/admin/upload_timetable.html` | `ScheduleSlot`, `Faculty`, `Subject`, `Batch` | `openpyxl`, `_normalize_day`, `_parse_cell_faculty_subject` | HTML |
| `admin/manual-attendance/` | `admin_manual_attendance` | `core/admin/manual_attendance.html` | `FacultyAttendance`, `Faculty`, `Batch` | slot resolution helpers | HTML |
| `student-dashboard/` | `student_dashboard` | `core/student/dashboard.html` | `Student`, schedules/attendance via view logic | student scope helpers | HTML |
| `admission/` | `admission_dashboard` | `core/admission/dashboard.html` | `AdmissionSifDraft`, `AdmissionYear` | `_admission_drafts_queryset` | HTML |
| `exam-section/` | `exam_section_dashboard` | `core/exam_section/dashboard.html` | Exam coordination models | semester/exam context | HTML |
| `exam-dr/paper-checking/` | `paper_checking_dashboard` | `core/exam_paper/checking_dashboard.html` | `PaperCheckingPhase`, … | paper duty helpers | HTML |

**Excel-only example:** `admin/daily-absent/excel/` → `daily_absent_excel` → no template → **`openpyxl`** → **`HttpResponse` XLSX**.

**JSON example:** `faculty/doubt-solving/students.json` → `faculty_doubt_students_data` → **`JsonResponse`**.

For **all** routes, combine **`core/urls.py`** + **`scripts/architecture_scan.py`** + grep `HttpResponse`/`redirect` in the target view function.

---

## 22. Mermaid diagrams

### 22.1 Request lifecycle

```mermaid
flowchart TD
    A[HTTP request] --> B{Path starts with /portal/ ?}
    B -->|yes| C{Authenticated?}
    B -->|no| Z[Other routes / accounts / admin]
    C -->|no| L[Redirect to LOGIN_URL]
    C -->|yes| D[FacultyWorkingDepartmentMiddleware]
    D --> E[InstituteSemesterMiddleware]
    E --> F[CoordinatorExamContextMiddleware]
    F --> G[View + ORM + template/response]
```

### 22.2 Attendance save (faculty)

```mermaid
flowchart TD
    S[POST faculty/attendance/save/] --> G{_faculty_portal_guard_redirect}
    G -->|blocked| R1[redirect faculty_dashboard]
    G -->|ok| L{_is_attendance_locked_for_date}
    L -->|locked| R2[redirect with error]
    L -->|open| U[update_or_create FacultyAttendance]
    U --> C[sync_faculty_combine_cache_for_attendance]
    C --> R3[redirect attendance entry]
```

---

## 23. Hierarchical flow trees

### 23.1 Timetable → Attendance

```
InstituteSemester
  └── Department
        ├── ScheduleSlot (versioned by effective_from)
        ├── Batch / Subject / Faculty
        └── TermPhase
              └── FacultyAttendance (per date, batch, slot)
```

### 23.2 Marks pipeline

```
Department
  └── ExamPhase
        └── ExamPhaseSubject
              └── StudentMark
```

### 23.3 Admission SIF (pre-enrollment)

```
AdmissionYear (UserRole.admission_year)
  └── AdmissionSifDraft
        └── PDF / print templates (admission_views + sif_pdf helpers)
```

---

## 24. Dependency tables

### 24.1 Module → depends on

| Consumer | Depends on |
|----------|------------|
| `views.py` | `models`, `accounts.models`, `schedule_utils`, `semester_scope`, `faculty_scope`, `sif_*`, `openpyxl`, … |
| `admission_views.py` | `AdmissionSifDraft`, `AdmissionYear`, `Department`, `Student`, `sif_template`, `sif_pdf` |
| `exam_coordination_views.py` | Exam supervision models, `User`, `UserRole`, semester/exam context |
| `paper_duty_views.py` | Paper checking/setting models |
| `middleware.py` | `semester_scope` |
| `context_processors.py` | `accounts.models`, `core.views` (some imports), `semester_scope` |

### 24.2 Template base dependencies

| Child base | Parent |
|------------|--------|
| `core/admin/base_admin.html` | `base.html` |
| `core/admission/base.html` | `base.html` |
| Most `core/exam_*.html` | `core/exam_portal_base.html` |

---

## 25. Scripts & maintenance

| Script | Purpose |
|--------|---------|
| `scripts/architecture_scan.py` | List templates referenced in `render()` calls under `core/` |
| `scripts/dump_url_routes.py` | Partial URL dump (regex; misses some multiline `path()`) |

**Recommendation:** For CI/docs freshness, replace regex dump with **`python manage.py show_urls`** if `django-extensions` is added, or a small AST walker over `urlpatterns`.

---

## Appendix A — Full route list

1. **Tab-separated (pattern, name, view):** `docs/PORTAL_URLS.tsv` (**274** `portal/` routes).  
2. **Source:** `core/urls.py`

---

## Appendix B — Template inventory (from scan)

<details>
<summary>Click to expand template paths (auto-generated list)</summary>

**views.py:** `404.html`, `500.html`, `core/admin/*`, `core/faculty/*`, `core/student/*`, `core/exam_admin/*`, `core/student_analytics.html`, … (89 entries — run `python scripts/architecture_scan.py`).

**admission_views:** `core/admission/*.html`, `core/faculty/sif_full_pdf.html`, `core/admission/admission_sif_student_pdf.html`

**exam_coordination_views:** `core/exam_dept/*.html`, `core/exam_section/*.html`, `core/faculty/exam_*.html`

**paper_duty_views:** `core/exam_paper/*.html`

**section_credit_views:** `core/exam_paper/section_credit_report.html`, `overall_faculty_report.html`

**dr_facilities_views:** `core/dr_facilities/dashboard.html`

</details>

---

*End of PROJECT_ARCHITECTURE_REPORT.md*
