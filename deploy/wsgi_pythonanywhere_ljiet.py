# Paste into PythonAnywhere WSGI file:
#   /var/www/ljiet_pythonanywhere_com_wsgi.py
#
# Forces the same SQLite file as manage.py (fixes "no such column" when web used another db).

import os
import sys
from pathlib import Path

project_home = '/home/LJIET/attendance_portal'
if project_home not in sys.path:
    sys.path.insert(0, project_home)

os.chdir(project_home)

# Must be set BEFORE Django loads config.settings
os.environ['SQLITE_PATH'] = str(Path(project_home) / 'db.sqlite3')

_env_file = Path(project_home) / '.env'
if _env_file.is_file():
    try:
        from dotenv import load_dotenv

        load_dotenv(dotenv_path=str(_env_file), override=True)
    except ImportError:
        pass
# .env wins, but never leave SQLITE_PATH pointing at old Attendance copy
os.environ['SQLITE_PATH'] = str(Path(project_home) / 'db.sqlite3')

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'config.settings')

from django.core.wsgi import get_wsgi_application

application = get_wsgi_application()
