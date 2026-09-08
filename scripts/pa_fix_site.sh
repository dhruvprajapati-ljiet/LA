#!/bin/bash
# Run on PythonAnywhere Bash after git pull:
#   cd ~/attendance_portal && bash scripts/pa_fix_site.sh
set -e
cd "$(dirname "$0")/.."
PA_VENV="${PA_VENV:-/home/LJIET/.virtualenvs/myenv}"
if [ ! -f "$PA_VENV/bin/activate" ]; then
  echo "Virtualenv not found at $PA_VENV"
  echo "Open Web tab -> copy Virtualenv path, then run:"
  echo "  PA_VENV=/home/LJIET/.virtualenvs/YOUR_ENV bash scripts/pa_fix_site.sh"
  exit 1
fi
# shellcheck source=/dev/null
source "$PA_VENV/bin/activate"
git pull origin main
pip install -r requirements.txt -q
python scripts/ensure_pythonanywhere_env.py
# Restore from backup if live DB is corrupt, then take a fresh verified backup.
python manage.py ensure_sqlite_healthy --backup || {
  echo "ERROR: SQLite is corrupt and no good backup exists."
  echo "Upload a valid db.sqlite3 (or backups/db_backup_latest.sqlite3), then re-run."
  exit 1
}
python scripts/repair_sqlite_schema.py
python manage.py migrate
python manage.py collectstatic --noinput
python manage.py clear_sif_pdf_cache
mkdir -p media/faculty_profile_photos backups
chmod -R u+rwX media backups 2>/dev/null || true
python manage.py show_database_path
echo ""
python manage.py showmigrations core | tail -n 8
echo ""
echo "Done. Web tab -> Reload (green button). Check error log if site still fails."
