# Deploy LJIET Attendance Portal to PythonAnywhere

This guide walks you through deploying the attendance portal on [PythonAnywhere](https://www.pythonanywhere.com).

---

## 1. Create a PythonAnywhere Account

1. Go to [pythonanywhere.com](https://www.pythonanywhere.com) and sign up (free tier available).
2. Note your username (e.g. `dhruvpd77`). Your site will be at `https://dhruvpd77.pythonanywhere.com`.

---

## 2. Upload the Project

### Option A: Clone from GitHub (recommended)

1. Open a **Bash console** on PythonAnywhere (Dashboard → Consoles → Bash).
2. Run:

```bash
cd ~
git clone https://github.com/dhruvpd77/attendance_portal.git
cd attendance_portal
```

The repo includes **`SIF 2025_9-JUL-25.xlsx`** at the project root. The portal builds all SIF forms from this file (`core/sif_template.py`). If it is missing, SIF pages will be empty.

### Option B: Upload manually

1. Zip your project folder locally.
2. In PythonAnywhere: **Files** tab → navigate to your home directory → **Upload a file**.
3. Upload the zip, then in Bash: `unzip attendance_portal.zip` and `cd attendance_portal`.

---

## 3. Create a Virtual Environment

In the Bash console:

```bash
cd ~/attendance_portal
python3.10 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

> Use the Python version shown in your PythonAnywhere account (e.g. 3.10 or 3.11).

---

## 4. Set Up Environment Variables

Create a `.env` file in the project root:

```bash
cd ~/attendance_portal
nano .env
```

Add (replace `YOUR_USERNAME` with your PythonAnywhere username):

```
SECRET_KEY=your-long-random-secret-key-here
DEBUG=False
ALLOWED_HOSTS=YOUR_USERNAME.pythonanywhere.com
```

Generate a secret key:

```bash
python -c "import secrets; print(secrets.token_urlsafe(50))"
```

Save and exit (Ctrl+O, Enter, Ctrl+X in nano).

---

## 5. Run Migrations and Collect Static Files

```bash
cd ~/attendance_portal
source venv/bin/activate
python manage.py migrate
python manage.py collectstatic --noinput
```

---

## 6. Create a Web App on PythonAnywhere

1. Go to **Web** tab in the PythonAnywhere dashboard.
2. Click **Add a new web app** → choose **Manual configuration** (not Django) → select your Python version.
3. After creation, in **Code** section:
   - **Source code**: `/home/YOUR_USERNAME/attendance_portal`
   - **Working directory**: `/home/YOUR_USERNAME/attendance_portal`

4. **WSGI configuration file**: Click the link to edit it. Replace the entire content with:

```python
import os
import sys

# Add project to path
path = '/home/YOUR_USERNAME/attendance_portal'
if path not in sys.path:
    sys.path.insert(0, path)

os.chdir(path)
os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'config.settings')

from django.core.wsgi import get_wsgi_application
application = get_wsgi_application()
```

Replace `YOUR_USERNAME` with your actual PythonAnywhere username in all three places.

Do **not** set `SQLITE_PATH` or `DATABASE_URL` on the Web tab to an old folder (e.g. `Attendance`) unless you migrate that database too. Prefer pinning in project `.env`:

```text
SQLITE_PATH=/home/YOUR_USERNAME/attendance_portal/db.sqlite3
```

5. **Virtualenv**: Set to `/home/YOUR_USERNAME/attendance_portal/venv`

6. **Static files** (in the Web tab, scroll to Static files):
   - URL: `/static/`
   - Directory: `/home/YOUR_USERNAME/attendance_portal/staticfiles`

7. **Media files** (optional, if you use file uploads):
   - URL: `/media/`
   - Directory: `/home/YOUR_USERNAME/attendance_portal/media`

---

## 7. Reload the Web App

Click the green **Reload** button in the Web tab.

---

## 8. Create a Superuser (First-Time Setup)

In the Bash console:

```bash
cd ~/attendance_portal
source venv/bin/activate
python manage.py createsuperuser
```

Follow the prompts to create an admin account.

---

## 9. Access Your Site

- **Main site**: `https://YOUR_USERNAME.pythonanywhere.com/`
- **Django admin (database tables):** `https://YOUR_USERNAME.pythonanywhere.com/dhoni/`  
  (The old `/admin/` URL returns 404.)
- **Portal (login)**: `https://YOUR_USERNAME.pythonanywhere.com/portal/`

---

## Troubleshooting

| Issue | Solution |
|-------|----------|
| **"Something went wrong" / Unhandled Exception after `git pull`** | Almost always: migrations not applied. In Bash run `python manage.py migrate`, then **Reload** the web app. See error log if migrate fails. |
| `OperationalError: no such column: ...faculty_show_daily_risky_student` | Run `python manage.py migrate` (needs migrations **0086–0088** from recent updates). |
| 500 error | Check **Web** → **Error log** (link on the Web tab) for the full traceback |
| Static files not loading | Ensure `collectstatic` ran and static mapping is correct |
| Import errors | Verify virtualenv path and that `pip install -r requirements.txt` completed |
| Database errors | Run `python manage.py migrate` again |

---

## Updating the App (After Code Changes)

```bash
cd ~/attendance_portal
git pull origin main
source venv/bin/activate
pip install -r requirements.txt
python manage.py migrate
python manage.py collectstatic --noinput
```

Then **Reload** the web app in the Web tab.

**Important:** `git pull` alone is not enough. New code often adds database columns (e.g. `faculty_show_daily_risky_student`). Skipping `migrate` causes every page (including `/portal/admin-dashboard/`) to crash with *Unhandled Exception*.

Quick check after pull:

```bash
python manage.py showmigrations core | tail -5
```

You should see `[X]` (applied) through `0088_daily_risky_default_off`. If any show `[ ]`, run `python manage.py migrate`.

### Update the official SIF Excel workbook (`SIF 2025_9-JUL-25.xlsx`)

The portal reads this file from the **project root** (`core/sif_template.py`). It is tracked in Git (see `.gitignore` exception for this filename).

**On your PC (after editing the Excel):**

1. Save the file as `SIF 2025_9-JUL-25.xlsx` in the project root (same folder as `manage.py`).
2. Commit and push:

```bash
cd attendance_portal
git add "SIF 2025_9-JUL-25.xlsx"
git commit -m "Update official SIF workbook (SIF 2025_9-JUL-25.xlsx)."
git push origin main
```

**On PythonAnywhere (fetch the updated workbook):**

```bash
cd ~/attendance_portal
git pull origin main
ls -la "SIF 2025_9-JUL-25.xlsx"
source venv/bin/activate
python -c "from core.sif_template import load_sif_sections; print('SIF sections:', len(load_sif_sections()))"
```

You should see the file (~385 KB) and a section count (e.g. `58`). Then click **Reload** on the **Web** tab.

> Parsed SIF data is cached in memory per worker. After `git pull`, **Reload** the web app so workers pick up the new file. The cache key uses the file’s size and modification time, so a replaced workbook is detected automatically on reload.
