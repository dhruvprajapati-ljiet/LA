# Paste into PythonAnywhere WSGI file for ljiet.pythonanywhere.com
# (/var/www/ljiet_pythonanywhere_com_wsgi.py)

import os
import sys

project_home = '/home/LJIET/attendance_portal'
if project_home not in sys.path:
    sys.path.insert(0, project_home)

os.chdir(project_home)
os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'config.settings')

from django.core.wsgi import get_wsgi_application

application = get_wsgi_application()
