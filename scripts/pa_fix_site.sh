#!/bin/bash
# Run on PythonAnywhere Bash after git pull:
#   cd ~/attendance_portal && bash scripts/pa_fix_site.sh
set -e
cd "$(dirname "$0")/.."
source /home/LJIET/.virtualenvs/myenv/bin/activate
git pull origin main
python scripts/ensure_pythonanywhere_env.py
python scripts/repair_sqlite_daily_risky_column.py
python manage.py migrate
python manage.py show_database_path
echo ""
echo "Next: paste deploy/wsgi_pythonanywhere_ljiet.py into your WSGI file, then Web -> Reload"
