#!/bin/bash
# Daily / hourly SQLite backup for PythonAnywhere scheduled tasks.
# Tasks tab command example:
#   /home/LJIET/attendance_portal/scripts/pa_daily_sqlite_backup.sh
set -e
cd "$(dirname "$0")/.."
PA_VENV="${PA_VENV:-/home/LJIET/.virtualenvs/myenv}"
# shellcheck source=/dev/null
source "$PA_VENV/bin/activate"
export SKIP_SQLITE_HEALTHCHECK=0
python manage.py ensure_sqlite_healthy --backup --keep 14
echo "SQLite backup OK at $(date -Is)"
