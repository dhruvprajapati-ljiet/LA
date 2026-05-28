# PythonAnywhere fix for LJIET (admin dashboard crash)

Error: `no such column: core_department.faculty_show_daily_risky_student`

**0086, 0087, 0088 are Django database migrations** — you check them in a **Bash console**, not on the Web tab.

---

## Step 1 — Fix Web tab (your screenshot)

On **Web** → **Static files**:

| Action | URL | Directory |
|--------|-----|-----------|
| **Delete** the bad row | *(Empty — red text)* | `/home/LJIET/attendance_portal` |
| **Edit** static | `/static/` | `/home/LJIET/attendance_portal/staticfiles` |
| **Edit** media | `/media/` | `/home/LJIET/attendance_portal/media` |

Do **not** use `/home/LJIET/Attendance/...` unless that is your only copy of the project.

Also confirm:

- **Source code / Working directory**: `/home/LJIET/attendance_portal`
- **Virtualenv**: `/home/LJIET/.virtualenvs/myenv`
- **WSGI file** contains: `path = '/home/LJIET/attendance_portal'`

Click **Reload** after saving.

---

## Step 2 — Apply migrations (Bash console)

```bash
cd /home/LJIET/attendance_portal
source /home/LJIET/.virtualenvs/myenv/bin/activate
git pull origin main
python manage.py migrate
python manage.py collectstatic --noinput
```

Check migrations (this is where you look for **[X]**):

```bash
python manage.py showmigrations core | grep -E "008[6-9]"
```

Expected:

```text
 [X] 0086_riskstudentmentorlog_attendance_daily_constraint
 [X] 0087_department_faculty_show_daily_risky_student
 [X] 0088_daily_risky_default_off
 [X] 0089_ensure_faculty_show_daily_risky_column
```

If any show **`[ ]`** (space, not X), `migrate` did not finish — read the error message.

---

## Step 3 — Confirm the correct database

```bash
cd /home/LJIET/attendance_portal
source /home/LJIET/.virtualenvs/myenv/bin/activate
python manage.py shell -c "
from django.conf import settings
from django.db import connection
print('Database file:', settings.DATABASES['default']['NAME'])
c = connection.cursor()
c.execute('PRAGMA table_info(core_department)')
cols = [r[1] for r in c.fetchall()]
print('faculty_show_daily_risky_student present:', 'faculty_show_daily_risky_student' in cols)
"
```

Must print `present: True`. Then **Reload** the web app.

---

## If `migrate` fails on 0086

Copy the full error from Bash and fix duplicate rows, or contact support with the log. Until 0086 succeeds, 0087 will not add the column.

---

## Old folder `Attendance` vs `attendance_portal`

If you still have `/home/LJIET/Attendance/`:

- The live site must use **one** project folder: `attendance_portal`
- Run `migrate` only there
- `db.sqlite3` for the live site is `/home/LJIET/attendance_portal/db.sqlite3` (unless `.env` sets `DATABASE_URL`)

Do not point static files at `Attendance` while the code runs from `attendance_portal`.
