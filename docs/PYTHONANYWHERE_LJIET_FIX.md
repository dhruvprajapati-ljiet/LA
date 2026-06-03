# PythonAnywhere fix for LJIET (admin dashboard crash)

## Site shows "Something went wrong" after git pull (Mar 2026 update)

**Wrong venv:** There is no `venv/` folder on LJIET. Always use:

```bash
source /home/LJIET/.virtualenvs/myenv/bin/activate
```

(Path is on **Web** tab → **Virtualenv** — copy yours if different.)

**One-shot fix** (after `git pull`):

```bash
cd /home/LJIET/attendance_portal
bash scripts/pa_fix_site.sh
```

Then **Web** → **Reload**.

Confirm new migrations applied:

```bash
python manage.py showmigrations core | grep -E "010[34]"
```

Both should show `[X]`:

```text
 [X] 0103_admissionyear_sif_title_settings
 [X] 0104_faculty_profile_photo
```

---

## Site still errors after migrate? (web uses wrong SQLite)

Run **both** in Bash:

```bash
cd /home/LJIET/attendance_portal
source /home/LJIET/.virtualenvs/myenv/bin/activate
git pull origin main
python scripts/repair_sqlite_daily_risky_column.py
```

Then **replace your WSGI file** with `deploy/wsgi_pythonanywhere_ljiet.py` (it forces `SQLITE_PATH` to `attendance_portal/db.sqlite3`).

**Web** → **Reload** → wait 60 seconds.

Or one script: `bash scripts/pa_fix_site.sh`

---

## One-command `.env` fix (after `git pull`)

```bash
cd /home/LJIET/attendance_portal
source /home/LJIET/.virtualenvs/myenv/bin/activate
git pull origin main
python scripts/ensure_pythonanywhere_env.py
python manage.py show_database_path
```

Then **Web** → **Reload**. Template for a full `.env`: `deploy/pythonanywhere-ljiet.env.example`.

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

---

## Shell says `column ok: True` but the website still errors

That means **Bash** and the **web workers** are using **different SQLite files**.

### A) Check PythonAnywhere Web → Environment variables

On the **Web** tab, scroll to **Environment variables**. If you see:

- `DATABASE_URL=...Attendance...`
- `SQLITE_PATH=/home/LJIET/Attendance/db.sqlite3`

either **delete** those entries or change them to:

```text
SQLITE_PATH=/home/LJIET/attendance_portal/db.sqlite3
```

Save, then **Reload** the web app.

### B) Pin the database in `.env`

```bash
nano /home/LJIET/attendance_portal/.env
```

Add or update (one line):

```text
SQLITE_PATH=/home/LJIET/attendance_portal/db.sqlite3
```

Save, **Reload** web app.

### C) Migrate the *other* database (if you still use `Attendance`)

```bash
cd /home/LJIET/attendance_portal
source /home/LJIET/.virtualenvs/myenv/bin/activate
SQLITE_PATH=/home/LJIET/Attendance/db.sqlite3 python manage.py migrate
```

(Only if that file exists and the site was using it before.)

### D) Force web workers to restart

1. Web tab → green **Reload**
2. Edit WSGI file → add a blank line at the end → Save (forces new workers)
3. Wait 30 seconds, then open the site again

### E) Confirm paths

```bash
cd /home/LJIET/attendance_portal
source /home/LJIET/.virtualenvs/myenv/bin/activate
python manage.py show_database_path
ls -la /home/LJIET/attendance_portal/db.sqlite3
ls -la /home/LJIET/Attendance/db.sqlite3 2>/dev/null || echo "No Attendance db"
grep -E 'DATABASE|SQLITE' .env 2>/dev/null || echo "No DATABASE/SQLITE in .env"
```

The path printed by `show_database_path` must be the file you migrated.
