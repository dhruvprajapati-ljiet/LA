# Paste into PythonAnywhere WSGI file:
#   /var/www/ljiet_pythonanywhere_com_wsgi.py
#
# Loads project .env, then picks the database:
#   - PostgreSQL when DB_ENGINE=postgresql or DATABASE_URL starts with postgres://
#   - SQLite otherwise (default SQLITE_PATH = project/db.sqlite3)
#
# Bash and the web app must use the same .env — do not set conflicting DB vars on the Web tab.

import os
import sys
from pathlib import Path

project_home = '/home/LJIET/attendance_portal'
if project_home not in sys.path:
    sys.path.insert(0, project_home)

os.chdir(project_home)

_env_file = Path(project_home) / '.env'
if _env_file.is_file():
    try:
        from dotenv import load_dotenv

        load_dotenv(dotenv_path=str(_env_file), override=True)
    except ImportError:
        pass


def _postgres_configured() -> bool:
    engine = (os.environ.get('DB_ENGINE') or '').strip().lower()
    if engine in ('postgresql', 'postgres', 'pg'):
        return True
    url = (os.environ.get('DATABASE_URL') or '').strip().lower()
    return url.startswith('postgres://') or url.startswith('postgresql://')


def _apply_database_env() -> None:
    if _postgres_configured():
        # PostgreSQL from .env — do not pin SQLite (config/database.py checks SQLITE_PATH first).
        os.environ.pop('SQLITE_PATH', None)
        return
    # SQLite: ignore stale DATABASE_URL from old PA Web-tab env vars.
    os.environ.pop('DATABASE_URL', None)
    if not (os.environ.get('SQLITE_PATH') or '').strip():
        os.environ['SQLITE_PATH'] = str(Path(project_home) / 'db.sqlite3')
    # Permanent SQLite safety defaults for PythonAnywhere (avoid WAL corruption).
    os.environ.setdefault('SQLITE_JOURNAL_MODE', 'DELETE')
    os.environ.setdefault('SQLITE_SYNCHRONOUS', 'FULL')
    os.environ.setdefault('SQLITE_AUTO_RESTORE', '1')
    os.environ.setdefault('SQLITE_BACKUP_DIR', str(Path(project_home) / 'backups'))


_apply_database_env()

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'config.settings')

from django.core.wsgi import get_wsgi_application

application = get_wsgi_application()
