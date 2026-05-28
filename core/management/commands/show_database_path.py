"""Print which database file Django is using (Bash vs web app must match)."""

from django.conf import settings
from django.core.management.base import BaseCommand
from django.db import connection


class Command(BaseCommand):
    help = 'Show DATABASES default NAME and whether faculty_show_daily_risky_student exists.'

    def handle(self, *args, **options):
        db = settings.DATABASES['default']
        name = db.get('NAME')
        self.stdout.write(f"ENGINE: {db.get('ENGINE')}")
        self.stdout.write(f"NAME:   {name}")
        if db.get('ENGINE', '').endswith('sqlite3'):
            with connection.cursor() as c:
                c.execute('PRAGMA table_info(core_department)')
                cols = [r[1] for r in c.fetchall()]
            ok = 'faculty_show_daily_risky_student' in cols
            self.stdout.write(
                self.style.SUCCESS(f"faculty_show_daily_risky_student: {'YES' if ok else 'NO'}")
                if ok
                else self.style.ERROR(f"faculty_show_daily_risky_student: {'YES' if ok else 'NO'}")
            )
        self.stdout.write('')
        self.stdout.write('If the website still errors, check Web - Environment variables on PythonAnywhere')
        self.stdout.write('may point SQLITE_PATH/DATABASE_URL elsewhere. Set .env to the same path and Reload.')
