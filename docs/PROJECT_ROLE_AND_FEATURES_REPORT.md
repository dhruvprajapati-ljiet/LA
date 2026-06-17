# Attendance Portal — Role-wise features & presentation guide

This document summarizes the **LJIET Attendance** Django web application: who can log in, what each role sees, and the main functional areas. Use it as a source for slides, demos, and stakeholder briefings.

---

## 1. Executive summary

The portal is an **institute operations system** that goes well beyond simple attendance. It covers:

- **Master data** (departments, batches, subjects, faculty, students, timetables, term phases).
- **Daily attendance** (faculty entry, locks, manual correction, cancellations, extra lectures, compilation and Excel exports).
- **Academic performance** (exam phases, marks upload, analytics, risk tracking, marksheets).
- **Mentorship & SIF** (Student Information Form — faculty and admin workflows, PDFs, Excel imports).
- **Pre-admission SIF** (admission-year–scoped drafts before full enrollment).
- **Exam coordination** (department supervision, paper checking/setting duties, DR facilities, credit analytics, section reports).

**Stack (high level):** Django 5.x, Bootstrap 5, Font Awesome, SQLite (default) or PostgreSQL, openpyxl for Excel, optional PDF generation for SIF.

**URL layout:**

| Path | Purpose |
|------|--------|
| `/` | Accounts app: login, logout, role redirect |
| `/login/` | Standard login |
| `/login/admission/` | Same authentication; **branded** page for admission staff (session flag for admission portal context) |
| `/portal/` | Main application (redirects to role-appropriate dashboard) |
| `/portal/home/` | Authenticated users → role redirect; others → login |
| `/dhoni/` | Django **admin** site (superuser/staff); `/admin/` is disabled (404) |

All primary app screens live under **`/portal/...`**.

---

## 2. Authentication & roles

### 2.1 How access works

- Users are Django `User` records with a **one-to-one** `UserRole` (`accounts.models.UserRole`).
- After login, **`role_redirect`** sends the user to the correct dashboard (`accounts/views.py`).
- If there is **no** `UserRole` but the user is **superuser or staff**, they are treated as **admin** and go to the admin dashboard.

### 2.2 Role list (canonical)

Defined in `accounts/models.py` — `UserRole.ROLE_CHOICES`:

| Code | Display name | Typical use |
|------|----------------|-------------|
| `admin` | Admin | Institute or department operations |
| `hod` | HOD | Head of department; subset of admin tools + HOD workflows |
| `exam_admin` | Exam Admin | Marks / exam analytics hub (narrower than full admin) |
| `exam_section` | Exam Section | Institute-level exam coordination (coordinators, operators, credits) |
| `dept_exam_parent` | Department exam coordinator (parent) | Department supervision hub + child sub-units |
| `dept_exam_child` | Department exam sub-unit (e.g. SY_1) | Sub-unit duties and completions |
| `admission` | Admission | Pre-enrollment SIF drafts for an **admission year** |
| `faculty` | Faculty | Teaching, attendance, mentorship, SIF, optional exam duties |
| `student` | Student | Dashboard and attendance analytics |

### 2.3 Admin sub-types (same `admin` role, different scope)

| Configuration | Effect |
|----------------|--------|
| **Super admin** | `role=admin`, **no** `department` → full institute admin sidebar (create departmental admins/HODs, admission years, exam management, semester super admins, institute risk criteria, lock admin access, etc.) |
| **Departmental admin** | `role=admin`, **`department`** set → limited to that department’s data and toggles |
| **Semester super admin** | `role=admin`, **`managed_institute_semester`** set (and rules in `UserRole.clean`) → super-admin–like powers **scoped to one academic semester** |
| **Django superuser/staff** | No `UserRole` required; redirected to admin dashboard like `admin` |

HOD (`hod`) shares the **admin dashboard** and much of the **admin navigation**, but **not** super-admin-only items (e.g. creating institute-wide admins). HOD gets extra items: **Lock admin access**, **Doubt requests**, **Project requests**, **Extra lecture requests** (when enabled for the department).

---

## 3. Post-login destinations (by role)

From `accounts/views.py` → `role_redirect`:

| Role | Default landing |
|------|------------------|
| `admin`, `hod` | `/portal/admin-dashboard/` |
| `exam_admin` | `/portal/exam-admin/` |
| `exam_section` | `/portal/exam-section/` |
| `dept_exam_parent`, `dept_exam_child` | `/portal/exam-dept/` |
| `faculty` | `/portal/faculty-dashboard/` |
| `admission` | `/portal/admission/` |
| `student` | `/portal/student-dashboard/` |

---

## 4. Feature inventory by role

Navigation is driven mainly by **`core/context_processors.py`** (`sidebar_links`). Below is a consolidated list aligned with the codebase.

### 4.1 Admin & HOD (`admin`, `hod`) — shared baseline

**Core administration**

- Dashboard, Analytics dashboard  
- Departments, Batches, Subjects, Faculties  
- **Generate credentials** (faculty/students), student CRUD + **CSV upload**  
- **SIF bulk import** (marksheet fetch, personal/MOOC/project titles/misc semester/less attendance/poor result, etc.)  
- **SIF students** (detail, PDF, web view)  
- Schedule, **Upload timetable**, **Term phases**  
- **Lock attendance time**, **Lecture cancellation**, **Add extra lecture**  
- **Manual attendance**, **Daily absent**, **Attendance sheet** (+ subject-wise)  
- **Lecture adjustment**, **Compile attendance**, **Overall / batchwise attendance**  
- **Notifications**  
- **Risk students (Excel)**, **Risk student info (logs)**  
- **Performance students** hub (student/mark analytics, marks report, exam phases, many Excel compile exports)  

**Conditional / scoped**

- **Daily report** export: **HOD** or **super admin**  
- **DR weekly load**, **Risky DR report**: when `can_access_dr_weekly_load_report` permits  
- **Export student data**, **Faculty portal management**: HOD, super admin, or semester super admin  
- **Department risk criteria**: when admin has a department; **Institute risk criteria**: super admin only  
- Department may **hide** risk-student-info nav via `faculty_show_risk_student_info` on `Department`  

**Super admin only (highlights)**

- **Departmental admins**, **Departmental HODs**  
- **Semester super admins** (full institute super admin only)  
- **Exam Management** (large module: exam section coordinators/operators, DR reports, credit analytics, paper checking/setting, credit settings, faculty reports, …)  
- **Lock admin access** (HOD lock weeks — also inserted for super admin)  
- **Admission years**  
- **Institute risk criteria**  

**HOD-only additions (on top of baseline)**

- **Lock admin access**  
- **Doubt requests** (review/delete)  
- **Project requests**  
- **Extra lecture requests** (if `Department.faculty_show_extra_lecture_requests`)  

---

### 4.2 Exam Admin (`exam_admin`)

Focused on **exam performance and uploads**, not full institute admin.

- **Exam Analytics Hub** (dashboard + multiple Excel exports: compiled by dept/all, subject-wise, phase compile, risk, top 10, …)  
- **Exam phases & uploads**  
- **Mark analytics (table)**  

---

### 4.3 Exam Section (`exam_section`)

Institute **exam coordination** sidebar:

- **Working academic semesters** (operators)  
- **Exam section** dashboard (create/delete/edit coordinators and operators, DR Excel exports, credit analytics, supervision credits, DR facilities, paper checking, paper setting, credit settings, section/overall faculty reports)  
- **Paper-check credits**, **Supervision credits**  
- **DR facilities**  
- **Paper checking**, **Paper setting**  
- **Credit settings**  
- **Section credit report**, **Overall faculty report**  

Context: `is_exam_coordination` is true for sidebar theming.

---

### 4.4 Department exam — Parent (`dept_exam_parent`)

- **Supervision** hub (link department, phases, uploads, child accounts, DR reports, credit analytics, paper modules, reports)  
- Same style of **Paper-check credits**, **Supervision credits**, **DR facilities**, **Paper checking**, **Paper setting**, **Credit settings**, **Section / overall faculty reports**  

---

### 4.5 Department exam — Child (`dept_exam_child`)

Sub-unit (e.g. **SY_1**) with a **slimmer** paper-setting rename/delete set than parent; still includes supervision dashboard, proxy supervision, credits, DR facilities, paper checking/setting, and reports.

---

### 4.6 Faculty (`faculty`)

Faculty sidebar is **dynamic** per **working department** and **department flags** (`faculty_show_*` on `Department` / semester `faculty_sif_enabled`).

**Typical items (when enabled):**

- Dashboard  
- **Mark attendance** (+ save)  
- **Extra lecture request**  
- **Doubt solving**, **Project solving** (optional)  
- **My DR weekly load**  
- **Mentorship students**  
- **SIF** (student list, detail, view, PDF; Excel imports: personal, MOOC, project titles, misc semester, less attendance, …)  
- **Risk student info** (logs, Excel, save, push to SIF)  
- **My exam duties** (supervision completion, paper-checking/setting completion requests) — if department allows  
- **Exam credits & analytics** — if allowed  
- **History — exam duties / credits** — when historical rows exist  
- **Student analytics** (optional)  
- **Mark analytics**, **Marks report**, **Student marksheet**  
- **Management** → faculty portal settings — only for users who **manage** faculty portal settings for the department  

**Exports:** faculty attendance report Excel, batchwise attendance Excel, various mark analytics Excel routes.

---

### 4.7 Student (`student`)

- **Dashboard**  
- **Attendance analytics**  

The sidebar lists the two items above; **`/portal/student/attendance-summary/`** is also available for attendance summary views linked from the UI.

---

### 4.8 Admission (`admission`)

Pre-enrollment **SIF drafts** (first workbook sections: personal pages + mentor), merit-keyed, print/PDF, Excel export (`core/admission_views.py`).

- **History** (dashboard listing drafts)  
- **New draft**  
- **Manage users** — only if `UserRole.admission_can_manage_users` is true (create additional admission logins for the **same intake**)  

**Scope:** `UserRole.admission_year` ties the login to one **AdmissionYear**; drafts and departments are limited to that intake.

**Super admin path:** create admission users via **`/portal/admin/admission-user/create/`** (`super_admin_admission_user_create`).

---

## 5. Major functional modules (cross-role)

### 5.1 Attendance lifecycle

- Timetable + schedule slots → faculty sees **today’s** lectures.  
- **Term phases** (e.g. T1–T4) bound analytics and reporting windows.  
- **Attendance lock** and **HOD week lock** for governance.  
- **Lecture cancellation** and **extra lectures** (with HOD approval path for requests).  
- **Lecture adjustment** and **merge** support (see models `LectureAdjustment`, `LectureMerge`).  
- **Manual attendance** for corrections.  
- **Compile** / **overall** / **batchwise** attendance and **daily absent** with Excel.

### 5.2 Marks, exams, and risk

- **Exam phases** with subject marks (`ExamPhase`, uploads, analytics).  
- **Performance / mark analytics** for admin and scoped faculty.  
- **Risk** at institute and department level (criteria + exports + mentor logs).  
- **Exam coordination** tracks **supervision**, **paper checking**, **paper setting**, **DR facilities**, and **credits** with Excel analytics.

### 5.3 SIF (enrolled students)

- **StudentSifRecord**-driven full SIF PDF/web view for faculty/admin.  
- **Bulk import** from Excel for many SIF sections (admin); faculty can import subsets for mentees where enabled.  
- Integration with **risk student info** (save to SIF).

### 5.4 Admission SIF (pre-enrollment)

- **AdmissionSifDraft** per admission year; PDF aligned to institute form.  
- Super admin configures **admission years**; admission users work only inside their year.

### 5.5 Credentials & communications

- Generate and download credentials (text/Excel), optional **email** sending for faculty/student batches.

---

## 6. Suggested presentation outline

1. **Title** — Institute attendance & academic operations portal.  
2. **Problem** — Fragmented attendance, marks, mentorship paperwork, exam duty tracking.  
3. **Solution** — Single Django portal with **role-based** dashboards.  
4. **Roles diagram** — Student → Faculty → HOD/Admin → Super admin / Exam section / Admission.  
5. **Demo flow A** — Admin sets department → batch → subjects → faculty → students → schedule → faculty marks attendance → reports.  
6. **Demo flow B** — Exam phases, marks upload, analytics, risk export.  
7. **Demo flow C** — Faculty mentorship + SIF PDF + Excel import.  
8. **Demo flow D** — Admission login → new SIF draft → print/PDF.  
9. **Demo flow E** — Exam coordination credits (exam section / dept parent / child).  
10. **Tech & deployment** — Django, DB, `collectstatic`, gunicorn; health check at `/health/`.  
11. **Security** — Login required decorators, role checks on views, scoped `UserRole` fields.

---

## 7. File map (for technical appendix)

| Area | Primary locations |
|------|-------------------|
| Roles & login | `accounts/models.py`, `accounts/views.py`, `accounts/urls.py` |
| URL routes | `core/urls.py`, `config/urls.py` |
| Sidebar / context | `core/context_processors.py` |
| Admin/faculty/student views | `core/views.py` (large) |
| Admission portal | `core/admission_views.py` |
| Exam coordination | `core/exam_coordination_views.py`, `paper_duty_views.py`, `dr_facilities_views.py`, `section_credit_views.py` |
| Models | `core/models.py`, `accounts/models.py` |
| Semester / admin scope | `core/semester_scope.py` |

---

## 8. README vs current product

The root **`README.md`** still describes a **minimal** three-role system (Admin, Faculty, Student). The live product includes **HOD**, **Exam Admin**, **Exam Section**, **Department exam parent/child**, **Admission**, semester-scoped admins, SIF, exam coordination, and richer analytics. Prefer **this document** (and the code references above) for accurate demos.

---

*Generated from repository structure and navigation code. Update this file when you add roles or rename URLs.*
